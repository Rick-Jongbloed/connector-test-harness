<#
.SYNOPSIS
    Live test of all Entra ID script changes of 2.8.1 (PR #57) on the test tenant, in one run without manual checks.
    Changes test data and restores it at the end (also after an error). Nothing is deleted: no accounts, no groups.

      A  Static      Resolve-MS-Entra-ExoError is the same, fixed version in every script
      B  Imports     groups, sub permissions, teamChannels, educationalGroups, account import; Invoke-MSEntraBatchRequest
                     (404 = empty, other error = stop)
      C  Uniqueness  own values, the same values for another person, values with ' + & #
      D  create      correlation (DryRun and real), givenName fallback only with Exchange integration, $filter with ' + & #,
                     correlateOnly/create and guestInvite/create (DryRun)
      E  update      manager only (no "No changes"), nothing changed, clear manager, Entra + mailbox + email addresses
                     (UpdateAccountExo once), empty HiddenFromAddressListsEnabled, DryRun
      F  enable / disable / delete
                     DryRun calls Set-Mailbox -WhatIf and changes nothing, real disable/enable with Exchange, revoke
                     sign-in sessions, empty HiddenFromAddressListsEnabled, enable without mailbox, delete with
                     deleteAccount false (real) and true (DryRun only)
      G  groups / educationalGroups grant
                     grant, grant again, revoke on a test group; error on an unknown group has HTTP details, no raw JSON
      H  teamChannels  DryRun, grant, grant again (idempotent), revoke DryRun, revoke, revoke again
      I  email authentication method   empty address = clear error, grant, revoke keeps it by default, revoke with $true
      J  phone authentication methods  mobile / alternateMobile / office from their own person field, 0... -> +31...,
                     empty number = clear error, revoke keeps by default, revoke with $true deletes

    The test user is the first user of testinput.json with a mailbox. Its original state (account, manager, mailbox,
    authentication methods) is saved first and restored at the end; the restore is checked as well.
    Writes results\<timestamp>_EntraLiveFull\entra-full.log and checks.csv.
#>
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),
    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json')
)


. (Join-Path $PSScriptRoot 'EntraTestCommon.ps1') -RunName 'EntraLiveFull' -LogName 'entra-full.log'

#region setup: test user, manager, snapshot
$testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
$userSelect = 'id,displayName,userPrincipalName,givenName,employeeId,jobTitle,accountEnabled,mail,mailNickname,proxyAddresses'
$script:user = $null; $script:mbx = $null
foreach ($candidate in @($testInput.Users)) {
    try {
        $u = Invoke-Graph "/users/$("$($candidate.Id)".Trim())?`$select=$userSelect"
        $m = Get-Mbx $u.id
        if ($m -and $u.accountEnabled) { $script:user = $u; $script:mbx = $m; break }
    }
    catch { }
}
if (-not $script:user) { Write-Log 'FATAL: no enabled test user with a mailbox in testinput.json' 'Red'; exit 1 }
$userId = $script:user.id
$domain = ($script:user.userPrincipalName -split '@')[1]
$managerCandidate = @($testInput.Users | Where-Object { "$($_.Id)".Trim() -ne $userId }) | Select-Object -First 1
$managerId = "$($managerCandidate.Id)".Trim()
$stamp = Get-Date -Format 'MMddHHmmss'
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Repo $branch@$commit | test user $($script:user.userPrincipalName) | manager candidate $($managerCandidate.Name)" 'Cyan'

$snapshot = [ordered]@{
    User      = $script:user
    ManagerId = $(try { (Invoke-Graph "/users/$userId/manager?`$select=id").id } catch { $null })
    Hidden    = [bool]$script:mbx.HiddenFromAddressListsEnabled
    CA10      = $script:mbx.CustomAttribute10
    Emails    = @($script:mbx.EmailAddresses)
    Phones    = $null
    EmailAuth = $null
}
$authMethodsAvailable = $true
try {
    $snapshot.Phones = @((Invoke-Graph "/users/$userId/authentication/phoneMethods").value)
    $snapshot.EmailAuth = @((Invoke-Graph "/users/$userId/authentication/emailMethods").value)
}
catch { $authMethodsAvailable = $false; $authMethodsError = Get-FirstLine $_.Exception.Message }
$snapshot | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $runFolder 'snapshot.json')
Write-Log "Snapshot saved: enabled $($script:user.accountEnabled), manager [$($snapshot.ManagerId)], hidden $($snapshot.Hidden), CA10 [$($snapshot.CA10)], $($snapshot.Emails.Count) addresses, $(@($snapshot.Phones).Count) phone / $(@($snapshot.EmailAuth).Count) email methods" 'Cyan'
$primarySmtp = @($snapshot.Emails) | Where-Object { $_ -cmatch '^SMTP:' } | Select-Object -First 1
$cleanup = [ordered]@{ AddedToTeam = $null; Channel = $null; ChannelUser = $null; TestGroupId = $null }
#endregion

try {
    #region A. Static: Resolve-MS-Entra-ExoError
    try {
    Write-Log '--- A. Resolve-MS-Entra-ExoError in all Entra scripts' 'Cyan'
    $exoFolders = 'sharedMailboxes', 'exchangeGroups', 'folderPermission', 'outOfOffice', 'regionalConfiguration'
    $files = Get-ChildItem -LiteralPath $RepoPath -Recurse -Filter '*.ps1' | Where-Object { $_.FullName -notmatch "[\\/]permissions[\\/]($($exoFolders -join '|'))[\\/]" -and $_.FullName -notmatch '[\\/]\.git[\\/]' }
    $resolveFiles = @($files | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw) -match 'function Resolve-MS-Entra-ExoError' })
    $wrong = @($resolveFiles | Where-Object { (Get-Content -LiteralPath $_.FullName -Raw).Contains('$($errorDetailsObject.details.message)') })
    Write-Check 'error.details.message read correctly in every script' ($resolveFiles.Count -gt 0 -and $wrong.Count -eq 0) "$($resolveFiles.Count) scripts with the function$(if ($wrong) { ", wrong in: $(($wrong.Name) -join ', ')" })"
    } catch { Write-SectionError 'A' $_ }
    #endregion

    #region B. Lists and imports
    try {
    Write-Log '--- B. Lists and imports ($batch)' 'Cyan'
    $r = Invoke-ConnectorScript 'permissions\groups\permissions.ps1'
    $groupPermissions = $r.Permissions
    Write-Check 'groups/permissions.ps1' ($r.Errors.Count -eq 0 -and $r.Permissions.Count -gt 0) "$($r.Permissions.Count) groups, $($r.Seconds) s"; Write-Detail $r
    $r = Invoke-ConnectorScript 'permissions\groups\importPermission.ps1'
    $imported = @($r.Output)
    Write-Check 'groups/importPermission.ps1' ($r.Errors.Count -eq 0 -and $imported.Count -gt 0) "$($imported.Count) items, $($r.Seconds) s"; Write-Detail $r
    $sample = $imported | Sort-Object { @($_.AccountReferences).Count } -Descending | Select-Object -First 3
    foreach ($entry in $sample) {
        $groupId = $entry.PermissionReference.Id
        $allForGroup = @($imported | Where-Object { $_.PermissionReference.Id -eq $groupId } | ForEach-Object { @($_.AccountReferences) })
        $direct = @((Get-GraphAll "/groups/$groupId/members/microsoft.graph.user?`$select=id&`$top=999") | ForEach-Object id)
        $same = ($allForGroup.Count -eq $direct.Count) -and (@($direct | Where-Object { $_ -notin $allForGroup }).Count -eq 0)
        Write-Check "import = direct members: $($entry.DisplayName)" $same "import $($allForGroup.Count), direct $($direct.Count)"
    }
    foreach ($s in 'permissions\groups\subPermissionsImport.ps1', 'permissions\groups\filterExamples\importOnlyMemberGroups.ps1', 'permissions\groups\filterExamples\importOnlyGuestGroups.ps1', 'permissions\teamChannels\importPermission.ps1', 'import.ps1', 'correlateOnly\import.ps1') {
        $r = Invoke-ConnectorScript $s
        Write-Check ($s -replace '\\', '/') ($r.Errors.Count -eq 0 -and $r.Audit -notmatch 'ERROR') "$(@($r.Output).Count) items, $($r.Seconds) s"; Write-Detail $r
    }
    $r = Invoke-ConnectorScript 'import.ps1'
    Write-Check 'import.ps1: test user in the import with id and enabled' (@($r.Output | Where-Object { "$($_.AccountReference)" -eq $userId -and $_.Enabled -eq $true }).Count -eq 1) "$(@($r.Output).Count) accounts" $r
    $r = Invoke-ConnectorScript 'permissions\teamChannels\permissions.ps1'
    $channelPermissions = $r.Permissions
    Write-Check 'teamChannels/permissions.ps1' ($r.Errors.Count -eq 0) "$($r.Permissions.Count) channel permissions, $($r.Seconds) s"; Write-Detail $r

    foreach ($s in 'members\permissions.ps1', 'members\import.ps1', 'members\importSubPermissions.ps1', 'owners\permissions.ps1', 'owners\import.ps1', 'owners\importSubPermissions.ps1') {
        # The educationalGroups scripts work on Microsoft 365 groups with a team (no Education API), so they run in any tenant
        $r = Invoke-ConnectorScript "permissions\educationalGroups\$s"
        Write-Check "educationalGroups/$($s -replace '\\', '/')" ($r.Errors.Count -eq 0 -and $r.Audit -notmatch 'ERROR') "$(@($r.Output).Count + $r.Permissions.Count) items, $($r.Seconds) s"; Write-Detail $r
    }

    # Invoke-MSEntraBatchRequest itself: 404 = empty result, any other failure stops
    $batchAst = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $RepoPath 'permissions\groups\importPermission.ps1'), [ref]$null, [ref]$null)
    $batchAst.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq 'Invoke-MSEntraBatchRequest' }, $false) | ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
    $someGroup = ($imported | Select-Object -First 1).PermissionReference.Id
    $res = Invoke-MSEntraBatchRequest -Requests @(@{ Method = 'GET'; Uri = "/groups/$([guid]::NewGuid())/members?`$select=id" }, @{ Method = 'GET'; Uri = "/groups/$someGroup/members?`$select=id" }) -Headers (Get-GraphHeaders)
    Write-Check 'batch: sub-request 404 = empty result, others returned' (@($res[0]).Count -eq 0 -and @($res[1]).Count -gt 0) "404 -> $(@($res[0]).Count) items, existing group -> $(@($res[1]).Count) items"
    $batchError = $null
    try { $null = Invoke-MSEntraBatchRequest -Requests @(@{ Method = 'GET'; Uri = "/groups?`$filter=thisIsNotAProperty eq 'x'" }) -Headers (Get-GraphHeaders) } catch { $batchError = $_ }
    Write-Check 'batch: sub-request 400 stops (no partial result)' ($null -ne $batchError) "$(if ($batchError) { Get-FirstLine $batchError.Exception.Message } else { 'no error, empty result was returned' })"
    } catch { Write-SectionError 'B' $_ }
    #endregion

    #region C. uniquenessCheck
    try {
    Write-Log '--- C. uniquenessCheck' 'Cyan'
    $special = "o'brien+test&x#$stamp"
    $ownData = @{ userPrincipalName = $script:user.userPrincipalName; mail = $script:user.mail; mailNickname = $script:user.mailNickname
        exchangeOnline = @{ emailAddresses = @($script:user.proxyAddresses) } }
    $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'update'; Account = $userId; Data = $ownData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $script:user.employeeId } })
    Write-Check 'uniqueness: own values on update = unique' ($r.Success -and $r.NonUniqueFields.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]"; Write-Detail $r
    $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; Data = $ownData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $special } })
    $expected = @('userPrincipalName', 'mail', 'mailNickname') | Where-Object { $ownData[$_] }
    Write-Check 'uniqueness: same values for another person = not unique' ($r.Success -and @($expected | Where-Object { $_ -notin $r.NonUniqueFields }).Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]"; Write-Detail $r
    $newData = @{ userPrincipalName = "$special@$domain"; mail = "$special@$domain"; mailNickname = "helloid.unique.$stamp"; exchangeOnline = @{ emailAddresses = @("SMTP:$special@$domain") } }
    $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; Data = $newData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $special } })
    Write-Check "uniqueness: values with ' + & # = unique, no error" ($r.Success -and $r.NonUniqueFields.Count -eq 0 -and $r.Errors.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]"; Write-Detail $r
    } catch { Write-SectionError 'C' $_ }
    #endregion

    #region D. create (correlation, fallback, filters)
    try {
    Write-Log '--- D. create, correlateOnly/create, guestInvite/create' 'Cyan'
    # Unique correlation values on the test user (restored at the end)
    $corrEmployeeId = "hid$stamp"; $corrGivenName = "HelloIDLive$stamp"
    Invoke-Graph "/users/$userId" 'PATCH' @{ employeeId = $corrEmployeeId; givenName = $corrGivenName } | Out-Null
    $found = (Wait-Findable "/users?`$filter=employeeId eq '$corrEmployeeId'&`$select=id") -and (Wait-Findable "/users?`$filter=givenName eq '$corrGivenName'&`$select=id")
    Write-Log "Test user: employeeId [$corrEmployeeId], givenName [$corrGivenName] set (searchable: $found)"
    # A new value can take a moment before every Graph replica finds it: a DryRun is repeated until it correlates
    function Invoke-UntilCorrelated([scriptblock]$Run, [scriptblock]$Done) {
        for ($attempt = 1; $attempt -le 6; $attempt++) { $res = & $Run; if (& $Done $res) { break }; Start-Sleep -Seconds 20 }
        $res | Add-Member -NotePropertyName Attempts -NotePropertyValue $attempt -Force; $res
    }
    $testPassword = @{ password = "Hl!$([guid]::NewGuid().ToString('N').Substring(0, 12))#A9z"; forceChangePasswordNextSignIn = $true }
    $createData = @{ displayName = $script:user.displayName; userPrincipalName = $script:user.userPrincipalName; employeeId = $corrEmployeeId; givenName = $corrGivenName
        passwordProfile = $testPassword; exchangeOnline = @{ HiddenFromAddressListsEnabled = $null } }
    $r = Invoke-UntilCorrelated { Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $corrEmployeeId; Data = $createData } -Config @{ setManagerOnCreate = $false; exchangeOnlineIntegration = $true } } { param($x) $x.Correlated }
    Write-Check 'create DryRun (Exchange): correlates on employeeId' ($r.Success -and $r.Correlated -and $r.AccountReference -eq $userId -and $r.GraphWrites.Count -eq 0) "actions [$($r.Actions)], reference [$($r.AccountReference)], attempt $($r.Attempts)" $r; Write-Detail $r
    $r = Invoke-ConnectorScript 'create.ps1' @{ CorrelationValue = $corrEmployeeId; Data = $createData } -Config @{ setManagerOnCreate = $false; exchangeOnlineIntegration = $true }
    Write-Check 'create (real, Exchange): correlates, writes nothing' ($r.Success -and $r.Correlated -and $r.AccountReference -eq $userId -and $r.GraphWrites.Count -eq 0 -and $r.ExoCalls.Count -eq 0) "actions [$($r.Actions)], writes $($r.GraphWrites.Count + $r.ExoCalls.Count)"; Write-Detail $r
    $fallbackData = @{ displayName = 'HelloID live test'; userPrincipalName = "helloid.live.$stamp@$domain"; mailNickname = "helloid.live.$stamp"; givenName = $corrGivenName; employeeId = $corrGivenName; passwordProfile = $testPassword }
    $r = Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $corrGivenName; Data = $fallbackData } -Config @{ setManagerOnCreate = $false; exchangeOnlineIntegration = $false }
    Write-Check 'create DryRun without Exchange: no givenName fallback' ($r.Success -and -not $r.Correlated -and $r.Audit -notmatch 'Retrying account creation' -and $r.Actions -match 'CreateAccountEntra' -and $r.GraphWrites.Count -eq 0) "actions [$($r.Actions)]"; Write-Detail $r
    $fallbackData.exchangeOnline = @{ EmailAddresses = @("SMTP:helloid.live.$stamp@$domain") }
    $r = Invoke-UntilCorrelated { Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $corrGivenName; Data = $fallbackData } -Config @{ setManagerOnCreate = $false; exchangeOnlineIntegration = $true } } { param($x) $x.Audit -match 'Retrying account creation' }
    Write-Check 'create DryRun with Exchange: givenName fallback finds the account (with id)' ($r.Success -and $r.Audit -match 'Retrying account creation' -and $r.AccountReference -eq $userId -and $r.GraphWrites.Count -eq 0 -and $r.ExoCalls.Count -eq 0) "actions [$($r.Actions)], reference [$($r.AccountReference)], attempt $($r.Attempts)" $r; Write-Detail $r
    $r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; CorrelationValue = $corrEmployeeId; Data = $ownData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $corrEmployeeId } })
    Write-Check 'uniqueness on create, person correlates to the test user: own values = unique' ($r.Success -and $r.NonUniqueFields.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]" $r; Write-Detail $r
    $r = Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $special; Data = @{ displayName = 'HelloID live test'; userPrincipalName = "helloid.live.$stamp@$domain"; employeeId = $special } } -Config @{ setManagerOnCreate = $false; exchangeOnlineIntegration = $false }
    Write-Check "create DryRun: correlation value with ' + & # = no error, would create" ($r.Success -and -not $r.Correlated -and $r.Errors.Count -eq 0 -and $r.Audit -notmatch 'ERROR') "actions [$($r.Actions)]"; Write-Detail $r
    $r = Invoke-ConnectorScript 'correlateOnly\create.ps1' @{ DryRun = $true; CorrelationValue = $corrEmployeeId; Data = @{ displayName = $null } }
    Write-Check 'correlateOnly/create: correlates on employeeId' ($r.Success -and $r.AccountReference -eq $userId) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    $r = Invoke-ConnectorScript 'correlateOnly\create.ps1' @{ DryRun = $true; CorrelationValue = $special; Data = @{ displayName = $null } }
    Write-Check "correlateOnly/create: value with ' + & # = 'No account found' (no 400)" ($r.Audit -match 'No account found' -and $r.Audit -notmatch 'Bad Request|BadRequest|400') "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    $guestPerson = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $special }; Manager = [pscustomobject]@{ ExternalId = $special } }
    $guestData = @{ invitedUserEmailAddress = "helloid.guest.$stamp@example.com"; invitedUserDisplayName = 'HelloID live test guest'; inviteRedirectUrl = 'https://myapps.microsoft.com'; sendInvitationMessage = $false; employeeId = $special }
    $r = Invoke-ConnectorScript 'guestInvite\create.ps1' @{ DryRun = $true; CorrelationValue = $special; Data = $guestData } $guestPerson -Config @{ setManagerOnCreate = $true }
    Write-Check "guestInvite/create DryRun: correlation and manager value with ' + & # = no error" ($r.Success -and $r.Errors.Count -eq 0 -and $r.Audit -notmatch 'ERROR' -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    } catch { Write-SectionError 'D' $_ }
    #endregion

    #region E. update
    try {
    Write-Log '--- E. update' 'Cyan'
    $newManager = if ($snapshot.ManagerId -eq $managerId) { "$(@($testInput.Users)[2].Id)".Trim() } else { $managerId }
    $baseData = @{ jobTitle = $script:user.jobTitle }
    $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $userId; ManagerAccount = $newManager; Data = $baseData } -Config @{ updateManagerOnUpdate = $true; exchangeOnlineIntegration = $false }
    $managerSet = Wait-Until { (Invoke-Graph "/users/$userId/manager?`$select=id").id -eq $newManager }
    Write-Check 'update: only manager changed = manager set, no "No changes" audit' ($r.Success -and $r.Actions -eq 'UpdateManager' -and $r.Audit -notmatch 'No changes' -and $managerSet) "actions [$($r.Actions)], manager in Graph: $managerSet"; Write-Detail $r
    $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $userId; ManagerAccount = $newManager; Data = $baseData } -Config @{ updateManagerOnUpdate = $true; exchangeOnlineIntegration = $false }
    Write-Check 'update: nothing changed = "No changes"' ($r.Success -and $r.Actions -eq 'NoChanges' -and $r.Audit -match 'No changes' -and $r.GraphWrites.Count -eq 0) "actions [$($r.Actions)]"; Write-Detail $r
    $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $userId; ManagerAccount = $null; Data = $baseData } -Config @{ updateManagerOnUpdate = $true; exchangeOnlineIntegration = $false }
    $managerCleared = Wait-Until { try { $null = Invoke-Graph "/users/$userId/manager?`$select=id"; $false } catch { (Get-StatusCode $_) -eq 404 } }
    Write-Check 'update: manager empty = manager removed' ($r.Success -and $r.Actions -eq 'ClearManager' -and $managerCleared) "actions [$($r.Actions)], removed in Graph: $managerCleared"; Write-Detail $r

    $newTitle = "HelloID live test $stamp"; $newCa10 = "helloid-live-$stamp"; $alias = "smtp:helloid.live.$stamp@$domain"
    $exoData = @{ jobTitle = $newTitle; exchangeOnline = @{ CustomAttribute10 = $newCa10; EmailAddresses = @($primarySmtp, $alias) } }
    $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $userId; Data = $exoData; DryRun = $true } -Config @{ updateManagerOnUpdate = $false; exchangeOnlineIntegration = $true }
    Write-Check 'update DryRun (Entra + mailbox): no changes made' ($r.Success -and $r.GraphWrites.Count -eq 0 -and $r.ExoCalls.Count -eq 0 -and $r.Actions -match 'UpdateAccountEntra') "actions [$($r.Actions)], writes $($r.GraphWrites.Count + $r.ExoCalls.Count)"; Write-Detail $r
    $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $userId; Data = $exoData } -Config @{ updateManagerOnUpdate = $false; exchangeOnlineIntegration = $true }
    $exoActionCount = ([regex]::Matches($r.Actions, 'UpdateAccountExo', 'IgnoreCase')).Count
    $applied = Wait-Until { $m = Get-Mbx $userId; $m.CustomAttribute10 -eq $newCa10 -and (@($m.EmailAddresses) -contains $alias) -and (Invoke-Graph "/users/$($userId)?`$select=jobTitle").jobTitle -eq $newTitle }
    Write-Check 'update: properties and email addresses changed = UpdateAccountExo once' ($r.Success -and $exoActionCount -eq 1 -and $r.ExoCalls.Count -eq 1 -and $applied) "actions [$($r.Actions)], Set-Mailbox calls $($r.ExoCalls.Count), applied: $applied"; Write-Detail $r
    $r = Invoke-ConnectorScript 'update.ps1' @{ Operation = 'update'; Account = $userId; Data = @{ jobTitle = $newTitle; exchangeOnline = @{ CustomAttribute10 = "$newCa10-b"; HiddenFromAddressListsEnabled = $null } } } -Config @{ updateManagerOnUpdate = $false; exchangeOnlineIntegration = $true }
    $hiddenSame = Wait-Until { $m = Get-Mbx $userId; $m.CustomAttribute10 -eq "$newCa10-b" -and [bool]$m.HiddenFromAddressListsEnabled -eq $snapshot.Hidden }
    Write-Check 'update: empty HiddenFromAddressListsEnabled = skipped, rest updated' ($r.Success -and $r.ExoCalls.Count -eq 1 -and $r.ExoCalls[0] -notmatch 'HiddenFromAddressListsEnabled' -and $hiddenSame) "Set-Mailbox: $($r.ExoCalls -join ' ; ')"; Write-Detail $r
    } catch { Write-SectionError 'E' $_ }
    #endregion

    #region F. enable / disable / delete
    try {
    Write-Log '--- F. enable, disable, delete' 'Cyan'
    $disableData = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'TRUE' } }
    $enableData = @{ accountEnabled = $true; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'FALSE' } }
    $exoOn = @{ exchangeOnlineIntegration = $true; revokeSignInSessionsOnDisable = $false; deleteAccount = $false }
    function Get-State { $m = Get-Mbx $userId; [pscustomobject]@{ Enabled = [bool](Invoke-Graph "/users/$($userId)?`$select=accountEnabled").accountEnabled; Hidden = [bool]$m.HiddenFromAddressListsEnabled } }
    $before = Get-State
    foreach ($case in @(
            @{ Name = 'disable'; Script = 'disable.ps1'; Data = $disableData; Config = $exoOn },
            @{ Name = 'enable'; Script = 'enable.ps1'; Data = $disableData; Config = $exoOn },
            @{ Name = 'delete (deleteAccount false)'; Script = 'delete.ps1'; Data = $disableData; Config = $exoOn })) {
        $r = Invoke-ConnectorScript $case.Script @{ Operation = 'delete'; Account = $userId; Data = $case.Data; DryRun = $true } -Config $case.Config
        $whatIf = @($r.ExoCalls | Where-Object { $_ -match '-WhatIf$' }).Count
        Write-Check "$($case.Name) DryRun: Set-Mailbox -WhatIf, nothing changed" ($r.Success -and $r.ExoCalls.Count -eq 1 -and $whatIf -eq 1 -and $r.GraphWrites.Count -eq 0) "Set-Mailbox: $($r.ExoCalls -join ' ; '), Graph writes $($r.GraphWrites.Count)"; Write-Detail $r
    }
    $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $userId; Data = $disableData; DryRun = $true } -Config @{ exchangeOnlineIntegration = $true; deleteAccount = $true }
    Write-Check 'delete DryRun (deleteAccount true): success, nothing deleted' ($r.Success -and $r.GraphWrites.Count -eq 0 -and $r.Audit -match 'Delete account was successful') "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    $after = Get-State
    Write-Check 'DryRun runs changed nothing' ($after.Enabled -eq $before.Enabled -and $after.Hidden -eq $before.Hidden) "enabled $($after.Enabled), hidden $($after.Hidden)"

    $r = Invoke-ConnectorScript 'disable.ps1' @{ Operation = 'disable'; Account = $userId; Data = $disableData } -Config @{ exchangeOnlineIntegration = $true; revokeSignInSessionsOnDisable = $true }
    $ok = Wait-Until { $s = Get-State; -not $s.Enabled -and $s.Hidden }
    Write-Check 'disable: account disabled, hidden, sign-in sessions revoked' ($r.Success -and $ok -and $r.Audit -match 'Revoking sign in sessions .* was successful' -and $r.ExoCalls.Count -eq 1) "actions [$($r.Actions)] | $($r.Audit)"; Write-Detail $r
    # Pause after a disable: a disable and enable within seconds can race with the sync between Entra ID and Exchange Online (seen: accountEnabled stayed false)
    Start-Sleep -Seconds 60
    $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $userId; Data = $enableData } -Config $exoOn
    $ok = Wait-Until { $s = Get-State; $s.Enabled -and -not $s.Hidden }
    Write-Check 'enable: account enabled, visible' ($r.Success -and $ok -and $r.ExoCalls.Count -eq 1) "$($r.Audit)"; Write-Detail $r
    # Pause between two changes of accountEnabled: a change within seconds of the previous one was seen to be lost (Entra ID)
    Start-Sleep -Seconds 60
    $r = Invoke-ConnectorScript 'disable.ps1' @{ Operation = 'disable'; Account = $userId; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = $null } } } -Config $exoOn
    $ok = Wait-Until { $s = Get-State; -not $s.Enabled -and -not $s.Hidden } 180
    $s = Get-State
    Write-Check 'disable: empty HiddenFromAddressListsEnabled = skipped, account disabled' ($r.Success -and $ok -and $r.ExoCalls.Count -eq 1 -and $r.ExoCalls[0] -notmatch 'Hidden') "Set-Mailbox: $($r.ExoCalls -join ' ; ') | state: enabled $($s.Enabled), hidden $($s.Hidden) | $($r.Audit)" $r; Write-Detail $r
    # Pause after a disable: a disable and enable within seconds can race with the sync between Entra ID and Exchange Online (seen: accountEnabled stayed false)
    Start-Sleep -Seconds 60
    $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $userId; Data = @{ accountEnabled = $true; exchangeOnline = @{ HiddenFromAddressListsEnabled = $null } } } -Config $exoOn
    $ok = Wait-Until { (Get-State).Enabled }
    Write-Check 'enable: empty HiddenFromAddressListsEnabled = skipped, account enabled' ($r.Success -and $ok -and $r.ExoCalls.Count -eq 1 -and $r.ExoCalls[0] -notmatch 'Hidden') "Set-Mailbox: $($r.ExoCalls -join ' ; ')"; Write-Detail $r
    # Pause between two changes of accountEnabled: a change within seconds of the previous one was seen to be lost (Entra ID)
    Start-Sleep -Seconds 60
    $r = Invoke-ConnectorScript 'delete.ps1' @{ Operation = 'delete'; Account = $userId; Data = $disableData } -Config $exoOn
    $ok = Wait-Until { $s = Get-State; -not $s.Enabled -and $s.Hidden } 180
    $s = Get-State
    Write-Check 'delete (deleteAccount false): account disabled and hidden, not deleted' ($r.Success -and $ok -and @($r.GraphWrites | Where-Object { $_ -match '^DELETE' }).Count -eq 0) "state: enabled $($s.Enabled), hidden $($s.Hidden) | $($r.Audit)" $r; Write-Detail $r
    # Pause after a disable: a disable and enable within seconds can race with the sync between Entra ID and Exchange Online (seen: accountEnabled stayed false)
    Start-Sleep -Seconds 60
    $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $userId; Data = $enableData } -Config $exoOn
    $ok = Wait-Until { $s = Get-State; $s.Enabled -and -not $s.Hidden } 240
    $s = Get-State
    Write-Check 'enable after delete: account back' ($r.Success -and $ok) "state: enabled $($s.Enabled), hidden $($s.Hidden) | $($r.Audit)" $r; Write-Detail $r

    # enable of an account without mailbox
    $noMailboxUser = $null
    $candidates = @((Invoke-Graph "/users?`$filter=userType eq 'Guest'&`$select=id,userPrincipalName&`$top=5").value) + @((Invoke-Graph "/users?`$filter=assignedLicenses/`$count eq 0 and userType eq 'Member'&`$count=true&`$select=id,userPrincipalName&`$top=10").value)
    foreach ($c in $candidates) {
        if ($null -eq (Get-EXOMailbox -Filter "ExternalDirectoryObjectId -eq '$($c.id)'" -ErrorAction SilentlyContinue)) { $noMailboxUser = $c; break }
    }
    if ($noMailboxUser) {
        # accountEnabled = its current value, so nothing changes on that account
        $currentEnabled = [bool](Invoke-Graph "/users/$($noMailboxUser.id)?`$select=accountEnabled").accountEnabled
        $r = Invoke-ConnectorScript 'enable.ps1' @{ Operation = 'enable'; Account = $noMailboxUser.id; Data = @{ accountEnabled = $currentEnabled; exchangeOnline = @{ HiddenFromAddressListsEnabled = $null } } } -Config $exoOn
        Write-Check 'enable without mailbox: Entra enabled, Exchange skipped with warning' ($r.Success -and $r.Audit -match 'no mailbox is associated' -and $r.ExoCalls.Count -eq 0) "$($noMailboxUser.userPrincipalName): $($r.Audit)"; Write-Detail $r
    }
    else { Write-Skip 'enable without mailbox' 'no guest or unlicensed member without mailbox found' }
    } catch { Write-SectionError 'F' $_ }
    #endregion

    #region G. groups / educationalGroups grant
    try {
    Write-Log '--- G. groups and educationalGroups grant' 'Cyan'
    $testGroupName = 'HelloID Entra live test'
    $testGroup = @((Invoke-Graph "/groups?`$filter=displayName eq '$testGroupName'&`$select=id,displayName").value) | Select-Object -First 1
    if (-not $testGroup) {
        try { $testGroup = Invoke-Graph '/groups' 'POST' @{ displayName = $testGroupName; mailEnabled = $false; mailNickname = 'helloid-entra-live-test'; securityEnabled = $true; description = 'Test group of the HelloID Entra connector live test' }; Write-Log "Test group created: $testGroupName" }
        catch { Write-Log "Test group could not be created ($(Get-FirstLine $_.Exception.Message)), using an existing security group" 'Yellow' }
    }
    if (-not $testGroup) {
        $testGroup = @((Invoke-Graph "/groups?`$filter=securityEnabled eq true and mailEnabled eq false&`$select=id,displayName,groupTypes&`$top=50").value) | Where-Object { $_.groupTypes -notcontains 'DynamicMembership' } |
            Where-Object { @((Invoke-Graph "/groups/$($_.id)/members?`$select=id&`$top=999").value.id) -notcontains $userId } | Select-Object -First 1
    }
    if ($testGroup) {
        $cleanup.TestGroupId = $testGroup.id
        $perm = @{ Id = $testGroup.id }
        function Test-IsMember { @((Get-GraphAll "/groups/$($testGroup.id)/members?`$select=id&`$top=999") | ForEach-Object id) -contains $userId }
        $r = Invoke-ConnectorScript 'permissions\groups\grantPermission.ps1' @{ Account = $userId; Permission = $perm; PermissionDisplayName = $testGroup.displayName }
        $ok = Wait-Until { Test-IsMember }
        Write-Check "groups grant: member of [$($testGroup.displayName)]" ($r.Success -and $ok) "$($r.Audit)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\groups\grantPermission.ps1' @{ Account = $userId; Permission = $perm; PermissionDisplayName = $testGroup.displayName }
        Write-Check 'groups grant again: success (already a member)' $r.Success "$($r.Audit)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\groups\revokePermission.ps1' @{ Account = $userId; Permission = $perm; PermissionDisplayName = $testGroup.displayName }
        $ok = Wait-Until { -not (Test-IsMember) }
        Write-Check 'groups revoke: member removed' ($r.Success -and $ok) "$($r.Audit)"; Write-Detail $r
    }
    else { Write-Skip 'groups grant/revoke' 'no test group available' }
    foreach ($s in 'permissions\groups\grantPermission.ps1', 'permissions\educationalGroups\members\grantPermission.ps1', 'permissions\educationalGroups\owners\grantPermission.ps1') {
        $r = Invoke-ConnectorScript $s @{ Account = $userId; Permission = @{ Id = [guid]::NewGuid().ToString() }; PermissionDisplayName = 'unknown group' }
        Write-Check "$($s -replace '\\', '/' -replace '^permissions/', ''): unknown group = error with HTTP details, no raw JSON" (-not $r.Success -and $r.Audit -match 'Error: \S' -and (Test-NoRawJson $r.Audit)) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    }
    } catch { Write-SectionError 'G' $_ }
    #endregion

    #region H. teamChannels
    try {
    Write-Log '--- H. teamChannels' 'Cyan'
    $memberChannels = @($channelPermissions | Where-Object { $_.identification.Role -eq 'Member' -and $_.displayName -match ' - private - ' })
    $channel = $null; $channelUser = $null
    $testUserIds = @($userId) + @($testInput.Users | ForEach-Object { "$($_.Id)".Trim() } | Where-Object { $_ -ne $userId })
    foreach ($c in ($memberChannels | Select-Object -First 15)) {
        $teamMembers = @((Get-GraphAll "/groups/$($c.identification.TeamId)/members?`$select=id&`$top=999") | ForEach-Object id)
        $channelMembers = @((Get-GraphAll "/teams/$($c.identification.TeamId)/channels/$($c.identification.ChannelId)/members") | ForEach-Object userId)
        $candidateUser = $testUserIds | Where-Object { $_ -in $teamMembers -and $_ -notin $channelMembers } | Select-Object -First 1
        if ($candidateUser) { $channel = $c; $channelUser = $candidateUser; break }
    }
    if (-not $channel -and $memberChannels.Count -gt 0) {
        # No test user in a team with a private channel: add the test user to the team for the duration of the test
        $channel = $memberChannels[0]; $channelUser = $userId
        Invoke-Graph "/groups/$($channel.identification.TeamId)/members/`$ref" 'POST' @{ '@odata.id' = "https://graph.microsoft.com/v1.0/directoryObjects/$userId" } | Out-Null
        $cleanup.AddedToTeam = @{ TeamId = $channel.identification.TeamId }
        Write-Log "Test user added to the team of [$($channel.displayName)] for this test (removed again at the end)"
        Start-Sleep -Seconds 30
    }
    if ($channel) {
        $cleanup.Channel = $channel; $cleanup.ChannelUser = $channelUser
        $perm = @{ ChannelId = $channel.identification.ChannelId; TeamId = $channel.identification.TeamId; Role = 'Member' }
        function Test-IsChannelMember { @((Get-GraphAll "/teams/$($perm.TeamId)/channels/$($perm.ChannelId)/members") | ForEach-Object userId) -contains $channelUser }
        Write-Log "Channel [$($channel.displayName)], user [$channelUser]"
        $r = Invoke-ConnectorScript 'permissions\teamChannels\grantPermission.ps1' @{ Account = $channelUser; Permission = $perm; PermissionDisplayName = $channel.displayName; DryRun = $true }
        Write-Check 'teamChannels grant DryRun: success, nothing changed' ($r.Success -and $r.GraphWrites.Count -eq 0) "Graph writes $($r.GraphWrites.Count)"; Write-Detail $r
        $attempt = 0
        do {
            $attempt++
            $r = Invoke-ConnectorScript 'permissions\teamChannels\grantPermission.ps1' @{ Account = $channelUser; Permission = $perm; PermissionDisplayName = $channel.displayName }
            if (-not $r.Success -and $cleanup.AddedToTeam -and $attempt -lt 6) { Start-Sleep -Seconds 30 }
        } while (-not $r.Success -and $cleanup.AddedToTeam -and $attempt -lt 6)
        $ok = Wait-Until { Test-IsChannelMember }
        Write-Check 'teamChannels grant: member of the channel' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)$(if ($attempt -gt 1) { " (attempt $attempt, team membership replication)" })"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\teamChannels\grantPermission.ps1' @{ Account = $channelUser; Permission = $perm; PermissionDisplayName = $channel.displayName }
        Write-Check 'teamChannels grant again: success (already a member)' $r.Success "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\teamChannels\revokePermission.ps1' @{ Account = $channelUser; Permission = $perm; PermissionDisplayName = $channel.displayName; DryRun = $true }
        Write-Check 'teamChannels revoke DryRun: success, still a member' ($r.Success -and $r.GraphWrites.Count -eq 0 -and (Test-IsChannelMember)) "Graph writes $($r.GraphWrites.Count)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\teamChannels\revokePermission.ps1' @{ Account = $channelUser; Permission = $perm; PermissionDisplayName = $channel.displayName }
        $ok = Wait-Until { -not (Test-IsChannelMember) }
        Write-Check 'teamChannels revoke: member removed' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\teamChannels\revokePermission.ps1' @{ Account = $channelUser; Permission = $perm; PermissionDisplayName = $channel.displayName }
        Write-Check 'teamChannels revoke again: success (nothing to revoke)' $r.Success "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    }
    else { Write-Skip 'teamChannels grant/revoke' 'no private channel found in the tenant' }
    } catch { Write-SectionError 'H' $_ }
    #endregion

    #region I + J. authentication methods
    try {
    if (-not $authMethodsAvailable) {
        Write-Skip 'email and phone authentication methods' "authentication methods cannot be read: $authMethodsError"
    }
    else {
        Write-Log '--- I. email authentication method' 'Cyan'
        $emailPerm = @{ Reference = '3ddfcfc8-9383-446f-83cc-3ab9be4be18f' }
        function Get-EmailMethod { @((Invoke-Graph "/users/$userId/authentication/emailMethods").value) | Select-Object -First 1 }
        if (Get-EmailMethod) { Invoke-Graph "/users/$userId/authentication/emailMethods/3ddfcfc8-9383-446f-83cc-3ab9be4be18f" 'DELETE' | Out-Null; $null = Wait-Until { -not (Get-EmailMethod) } }
        $emailPerson = { param($mail) [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'x'; Contact = [pscustomobject]@{ Personal = [pscustomobject]@{ Email = $mail } } } } }
        $r = Invoke-ConnectorScript 'permissions\emailAuthenticationMethods\grantPermission.ps1' @{ Account = $userId; Permission = $emailPerm } (& $emailPerson '')
        Write-Check 'email grant without address: clear error (no Graph 400)' (-not $r.Success -and $r.Audit -match 'no email address' -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        $testMail = "helloid.live.$stamp@example.com"
        $r = Invoke-ConnectorScript 'permissions\emailAuthenticationMethods\grantPermission.ps1' @{ Account = $userId; Permission = $emailPerm } (& $emailPerson $testMail)
        $ok = Wait-Until { (Get-EmailMethod).emailAddress -eq $testMail }
        Write-Check 'email grant: method registered' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\emailAuthenticationMethods\revokePermission.ps1' @{ Account = $userId; Permission = $emailPerm } (& $emailPerson $testMail)
        Start-Sleep -Seconds 5
        Write-Check 'email revoke (default $removeWhenRevokingEntitlement = $false): method kept' ($r.Success -and $r.GraphWrites.Count -eq 0 -and (Get-EmailMethod).emailAddress -eq $testMail) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        $r = Invoke-ConnectorScript 'permissions\emailAuthenticationMethods\revokePermission.ps1' @{ Account = $userId; Permission = $emailPerm } (& $emailPerson $testMail) -Patch @{ '$removeWhenRevokingEntitlement = $false' = '$removeWhenRevokingEntitlement = $true' }
        $ok = Wait-Until { -not (Get-EmailMethod) }
        Write-Check 'email revoke ($removeWhenRevokingEntitlement = $true): method deleted' ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)"; Write-Detail $r

        Write-Log '--- J. phone authentication methods' 'Cyan'
        $phoneIds = @{ mobile = '3179e48a-750b-4051-897c-87b9720928f7'; alternateMobile = 'b6332ec1-7057-4abe-9331-3d72feddfe41'; office = 'e37fc753-ff3b-4958-9484-eaa9425c82bc' }
        function Get-Phones { $h = @{}; @((Invoke-Graph "/users/$userId/authentication/phoneMethods").value) | ForEach-Object { $h[$_.phoneType] = ($_.phoneNumber -replace '\s', '') }; $h }
        foreach ($type in 'alternateMobile', 'office', 'mobile') {
            if ((Get-Phones).ContainsKey($type)) { Invoke-Graph "/users/$userId/authentication/phoneMethods/$($phoneIds[$type])" 'DELETE' | Out-Null; $null = Wait-Until { -not (Get-Phones).ContainsKey($type) } }
        }
        $phonePerson = { param($personalMobile, $businessMobile, $businessFixed)
            [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'x'; Contact = [pscustomobject]@{
                        Personal = [pscustomobject]@{ Phone = [pscustomobject]@{ Mobile = $personalMobile } }
                        Business = [pscustomobject]@{ Phone = [pscustomobject]@{ Mobile = $businessMobile; Fixed = $businessFixed } } } } } }
        $person = & $phonePerson '06-12345678' '06 87654321' '020-1234567'
        $expectedPhone = @{ mobile = '+31612345678'; alternateMobile = '+31687654321'; office = '+31201234567' }
        foreach ($type in 'mobile', 'alternateMobile', 'office') {
            $r = Invoke-ConnectorScript 'permissions\phoneAuthenticationMethods\grantPermission.ps1' @{ Account = $userId; Permission = @{ Reference = $phoneIds[$type]; Type = $type } } $person
            $ok = Wait-Until { (Get-Phones)[$type] -eq $expectedPhone[$type] }
            Write-Check "phone grant ${type}: $($expectedPhone[$type])" ($r.Success -and $ok) "Graph: [$((Get-Phones)[$type])] | $(Get-FirstLine $r.Audit)"; Write-Detail $r
        }
        $r = Invoke-ConnectorScript 'permissions\phoneAuthenticationMethods\revokePermission.ps1' @{ Account = $userId; Permission = @{ Reference = $phoneIds.office; Type = 'office' } } $person
        Start-Sleep -Seconds 5
        Write-Check 'phone revoke office (default $removeWhenRevokingEntitlement = $false): kept' ($r.Success -and $r.GraphWrites.Count -eq 0 -and (Get-Phones).ContainsKey('office') -and $r.Audit -match 'Configured to not delete') "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        foreach ($type in 'office', 'alternateMobile', 'mobile') {
            $r = Invoke-ConnectorScript 'permissions\phoneAuthenticationMethods\revokePermission.ps1' @{ Account = $userId; Permission = @{ Reference = $phoneIds[$type]; Type = $type } } $person -Patch @{ '$removeWhenRevokingEntitlement = $false' = '$removeWhenRevokingEntitlement = $true' }
            $ok = Wait-Until { -not (Get-Phones).ContainsKey($type) }
            Write-Check "phone revoke $type (`$removeWhenRevokingEntitlement = `$true): deleted" ($r.Success -and $ok) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
        }
        $r = Invoke-ConnectorScript 'permissions\phoneAuthenticationMethods\grantPermission.ps1' @{ Account = $userId; Permission = @{ Reference = $phoneIds.office; Type = 'office' } } (& $phonePerson '0612345678' '' '')
        Write-Check 'phone grant office without number: clear error (no Graph 400)' (-not $r.Success -and $r.Audit -match 'no phone number for type \[office\]' -and $r.GraphWrites.Count -eq 0) "$(Get-FirstLine $r.Audit)"; Write-Detail $r
    }
    } catch { Write-SectionError 'I + J' $_ }
    #endregion
}
catch {
    Write-Log "FATAL: $(Get-FirstLine $_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    $script:verdicts.Add([pscustomobject]@{ Check = 'test run'; Result = 'FAIL'; Detail = "stopped: $(Get-FirstLine $_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" })
}
finally {
    #region restore
    Write-Log '--- restore test user' 'Cyan'
    $restoreErrors = [System.Collections.Generic.List[string]]::new()
    function Invoke-Restore([string]$Name, [scriptblock]$Action) { try { & $Action } catch { $restoreErrors.Add("${Name}: $(Get-FirstLine $_.Exception.Message)"); Write-Log "Restore $Name failed: $(Get-FirstLine $_.Exception.Message)" 'Red' } }
    $orig = $snapshot.User
    Invoke-Restore 'account' { Invoke-Graph "/users/$userId" 'PATCH' @{ accountEnabled = [bool]$orig.accountEnabled; jobTitle = $orig.jobTitle; employeeId = $orig.employeeId; givenName = $orig.givenName } | Out-Null }
    Invoke-Restore 'manager' {
        $current = try { (Invoke-Graph "/users/$userId/manager?`$select=id").id } catch { $null }
        if ($snapshot.ManagerId -and $current -ne $snapshot.ManagerId) { Invoke-Graph "/users/$userId/manager/`$ref" 'PUT' @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$($snapshot.ManagerId)" } | Out-Null }
        elseif (-not $snapshot.ManagerId -and $current) { Invoke-Graph "/users/$userId/manager/`$ref" 'DELETE' | Out-Null }
    }
    Invoke-Restore 'mailbox' {
        $added = @((Get-Mbx $userId).EmailAddresses | Where-Object { $_ -notin @($snapshot.Emails) })
        $restoreParams = @{ Identity = $userId; HiddenFromAddressListsEnabled = $snapshot.Hidden; CustomAttribute10 = $snapshot.CA10 }
        if ($added.Count) { $restoreParams.EmailAddresses = @{ remove = $added } }
        Set-MailboxDirect $restoreParams
    }
    if ($authMethodsAvailable) {
        Invoke-Restore 'email method' {
            $current = @((Invoke-Graph "/users/$userId/authentication/emailMethods").value) | Select-Object -First 1
            $original = @($snapshot.EmailAuth) | Select-Object -First 1
            if ($current -and (-not $original -or $current.emailAddress -ne $original.emailAddress)) { Invoke-Graph "/users/$userId/authentication/emailMethods/$($current.id)" 'DELETE' | Out-Null; Start-Sleep -Seconds 5; $current = $null }
            if ($original -and -not $current) { Invoke-Graph "/users/$userId/authentication/emailMethods" 'POST' @{ emailAddress = $original.emailAddress } | Out-Null }
        }
        Invoke-Restore 'phone methods' {
            $current = @((Invoke-Graph "/users/$userId/authentication/phoneMethods").value)
            foreach ($type in 'alternateMobile', 'office', 'mobile') {
                $c = $current | Where-Object phoneType -eq $type; $o = @($snapshot.Phones) | Where-Object phoneType -eq $type
                if ($c -and (-not $o -or ($c.phoneNumber -replace '\s', '') -ne ($o.phoneNumber -replace '\s', ''))) { Invoke-Graph "/users/$userId/authentication/phoneMethods/$($c.id)" 'DELETE' | Out-Null }
            }
            Start-Sleep -Seconds 5
            $current = @((Invoke-Graph "/users/$userId/authentication/phoneMethods").value)
            foreach ($type in 'mobile', 'alternateMobile', 'office') {
                $o = @($snapshot.Phones) | Where-Object phoneType -eq $type
                if ($o -and -not ($current | Where-Object phoneType -eq $type)) { Invoke-Graph "/users/$userId/authentication/phoneMethods" 'POST' @{ phoneNumber = $o.phoneNumber; phoneType = $type } | Out-Null }
            }
        }
    }
    if ($cleanup.Channel -and $cleanup.ChannelUser) {
        Invoke-Restore 'channel membership' {
            $m = @((Get-GraphAll "/teams/$($cleanup.Channel.identification.TeamId)/channels/$($cleanup.Channel.identification.ChannelId)/members") | Where-Object userId -eq $cleanup.ChannelUser)
            foreach ($x in $m) { Invoke-Graph "/teams/$($cleanup.Channel.identification.TeamId)/channels/$($cleanup.Channel.identification.ChannelId)/members/$($x.id)" 'DELETE' | Out-Null }
        }
    }
    if ($cleanup.AddedToTeam) { Invoke-Restore 'team membership' { Invoke-Graph "/groups/$($cleanup.AddedToTeam.TeamId)/members/$userId/`$ref" 'DELETE' | Out-Null } }
    if ($cleanup.TestGroupId) {
        Invoke-Restore 'test group membership' { try { Invoke-Graph "/groups/$($cleanup.TestGroupId)/members/$userId/`$ref" 'DELETE' | Out-Null } catch { if ((Get-StatusCode $_) -ne 404) { throw } } }
    }

    # Check the restore
    $restored = Wait-Until {
        $u = Invoke-Graph "/users/$($userId)?`$select=$userSelect"; $m = Get-Mbx $userId
        $mgr = try { (Invoke-Graph "/users/$userId/manager?`$select=id").id } catch { $null }
        $u.accountEnabled -eq $orig.accountEnabled -and $u.jobTitle -eq $orig.jobTitle -and $u.employeeId -eq $orig.employeeId -and $u.givenName -eq $orig.givenName -and
        "$mgr" -eq "$($snapshot.ManagerId)" -and [bool]$m.HiddenFromAddressListsEnabled -eq $snapshot.Hidden -and "$($m.CustomAttribute10)" -eq "$($snapshot.CA10)" -and
        ((@($m.EmailAddresses) | Sort-Object) -join ',') -eq ((@($snapshot.Emails) | Sort-Object) -join ',')
    } 120
    $authRestored = $true
    if ($authMethodsAvailable) {
        $authRestored = Wait-Until {
            $p = (@((Invoke-Graph "/users/$userId/authentication/phoneMethods").value) | ForEach-Object { "$($_.phoneType)=$($_.phoneNumber -replace '\s', '')" } | Sort-Object) -join ','
            $e = (@((Invoke-Graph "/users/$userId/authentication/emailMethods").value) | ForEach-Object emailAddress | Sort-Object) -join ','
            $p -eq ((@($snapshot.Phones) | ForEach-Object { "$($_.phoneType)=$($_.phoneNumber -replace '\s', '')" } | Sort-Object) -join ',') -and $e -eq ((@($snapshot.EmailAuth) | ForEach-Object emailAddress | Sort-Object) -join ',')
        } 60
    }
    Write-Check 'test user restored (account, manager, mailbox, authentication methods)' ($restored -and $authRestored -and $restoreErrors.Count -eq 0) "account/mailbox: $restored, authentication methods: $authRestored$(if ($restoreErrors.Count) { ", errors: $($restoreErrors -join '; ')" })"
    #endregion

    Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue | Out-Null
    Write-Summary
}
