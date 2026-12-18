# Mock suite for the Entra-script fixes (review 18-11-2026). Usage: pwsh Invoke-EntraMockSuite.ps1 -RepoPath <repo>
param([Parameter(Mandatory)][string]$RepoPath)
$runner = Join-Path $PSScriptRoot 'Invoke-EntraMock.ps1'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_EntraMock"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$script:logPath = Join-Path $runFolder 'mock.log'
function Write-Host {
    # Also writes every line to results\<time>_EntraMock\mock.log
    param([Parameter(Position = 0)][object]$Object, [object]$ForegroundColor)
    if ($ForegroundColor) { Microsoft.PowerShell.Utility\Write-Host $Object -ForegroundColor $ForegroundColor } else { Microsoft.PowerShell.Utility\Write-Host $Object }
    Add-Content -LiteralPath $script:logPath -Value "$Object"
}
$results = [System.Collections.Generic.List[object]]::new()
function Test-Case([string]$Name, [string]$Script, [hashtable]$Params, [scriptblock]$Check) {
    $r = & $runner -ScriptPath (Join-Path $RepoPath $Script) @Params
    $ok = $false; $why = ''
    try { $ok = [bool](& $Check $r) } catch { $why = "$_" }
    $results.Add([pscustomobject]@{ Name = $Name; Pass = $ok })
    Write-Host ("{0} {1}" -f $(if ($ok) { 'PASS' } else { 'FAIL' }), $Name) -ForegroundColor $(if ($ok) { 'Green' } else { 'Red' })
    if (-not $ok) {
        Write-Host "   success=$($r.Success) $why"; $r.Audit | ForEach-Object { Write-Host "   audit: $_" }
        $r.Calls | ForEach-Object { Write-Host "   call: $($_.Substring(0, [Math]::Min(200, $_.Length)))" }
        $r.Warnings + $r.Errors | ForEach-Object { Write-Host "   msg: $_" }
    }
}
$user = @{ id = 'user-1'; displayName = 'Test' }

#region authentication methods
$emailRoutes = @(
    @{ Method = 'GET'; Match = 'users/user-1\?'; Body = $user }
    @{ Method = 'GET'; Match = 'emailMethods$'; Body = @{ value = @(@{ id = '3ddfcfc8-9383-446f-83cc-3ab9be4be18f'; emailAddress = 'old@x.nl' }) } }
    @{ Method = 'DELETE'; Match = 'emailMethods/'; Body = $null }
)
Test-Case 'email revoke default keeps the method (no DELETE)' 'permissions/emailAuthenticationMethods/revokePermission.ps1' @{ Routes = $emailRoutes; ActionContext = @{ Permission = @{ Reference = '3ddfcfc8-9383-446f-83cc-3ab9be4be18f' } } } {
    param($r) $r.Success -and -not ($r.Calls -match '^DELETE') }

$phoneRoutes = @(
    @{ Method = 'GET'; Match = 'users/user-1\?'; Body = $user }
    @{ Method = 'GET'; Match = 'phoneMethods$'; Body = @{ value = @(@{ id = '3179e48a-750b-4051-897c-87b9720928f7'; phoneType = 'mobile'; phoneNumber = '+31 612345678' }) } }
    @{ Method = 'DELETE'; Match = 'phoneMethods/'; Body = $null }
)
Test-Case 'phone revoke finds the existing method (skip, not "no existing data")' 'permissions/phoneAuthenticationMethods/revokePermission.ps1' @{ Routes = $phoneRoutes; ActionContext = @{ Permission = @{ Reference = '3179e48a-750b-4051-897c-87b9720928f7'; Type = 'mobile' } } } {
    param($r) $r.Success -and -not ($r.Calls -match '^DELETE') -and ($r.Audit -match 'Configured to not delete') }

$phoneGrantRoutes = @(
    @{ Method = 'GET'; Match = 'users/user-1\?'; Body = $user }
    @{ Method = 'GET'; Match = 'phoneMethods$'; Body = @{ value = @() } }
    @{ Method = 'POST'; Match = 'phoneMethods$'; Body = @{ id = 'x' } }
)
$person = @{ Person = @{ Contact = @{ Personal = @{ Phone = @{ Mobile = '06-11111111' }; Email = '' }; Business = @{ Phone = @{ Mobile = '06 22222222'; Fixed = '0201234567' } } } } }
Test-Case 'phone grant office uses Business.Phone.Fixed' 'permissions/phoneAuthenticationMethods/grantPermission.ps1' @{ Routes = $phoneGrantRoutes; PersonContext = $person; ActionContext = @{ Permission = @{ Reference = 'e37fc753-ff3b-4958-9484-eaa9425c82bc'; Type = 'office' } } } {
    param($r) $r.Success -and ($r.Calls -match '(?s)^POST .*phoneMethods.*\+31201234567') -and ($r.Calls -match '(?s)^POST .*phoneMethods.*"office"') }
Test-Case 'phone grant alternateMobile uses Business.Phone.Mobile' 'permissions/phoneAuthenticationMethods/grantPermission.ps1' @{ Routes = $phoneGrantRoutes; PersonContext = $person; ActionContext = @{ Permission = @{ Reference = 'b6332ec1-7057-4abe-9331-3d72feddfe41'; Type = 'alternateMobile' } } } {
    param($r) $r.Success -and ($r.Calls -match '(?s)^POST .*\+31622222222') }
$personNoPhone = @{ Person = @{ Contact = @{ Personal = @{ Phone = @{ Mobile = '' } }; Business = @{ Phone = @{ Mobile = ''; Fixed = '' } } } } }
Test-Case 'phone grant without number fails with a clear message (no POST)' 'permissions/phoneAuthenticationMethods/grantPermission.ps1' @{ Routes = $phoneGrantRoutes; PersonContext = $personNoPhone; ActionContext = @{ Permission = @{ Reference = '3179e48a-750b-4051-897c-87b9720928f7'; Type = 'mobile' } } } {
    param($r) -not $r.Success -and ($r.Audit -match 'no phone number') -and -not ($r.Calls -match '^POST') }
$emailGrantRoutes = @(
    @{ Method = 'GET'; Match = 'users/user-1\?'; Body = $user }
    @{ Method = 'GET'; Match = 'emailMethods$'; Body = @{ value = @() } }
    @{ Method = 'POST'; Match = 'emailMethods$'; Body = @{ id = 'x' } }
)
Test-Case 'email grant without address fails with a clear message (no POST)' 'permissions/emailAuthenticationMethods/grantPermission.ps1' @{ Routes = $emailGrantRoutes; PersonContext = $person; ActionContext = @{ Permission = @{ Reference = '3ddfcfc8-9383-446f-83cc-3ab9be4be18f' } } } {
    param($r) -not $r.Success -and ($r.Audit -match 'no email address') -and -not ($r.Calls -match '^POST') }
#endregion

#region groups grant
$groupErr = @{ error = @{ code = 'Request_BadRequest'; message = 'One or more added object references already exist for the following modified properties: ''members''.' } }
Test-Case 'groups grant: already member = success' 'permissions/groups/grantPermission.ps1' @{ ActionContext = @{ Permission = @{ Id = 'g1' } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = $user }, @{ Method = 'POST'; Match = 'groups/g1/members'; Status = 400; Body = $groupErr }) } {
    param($r) $r.Success }
Test-Case 'groups grant: other error gives a readable message, no raw JSON' 'permissions/groups/grantPermission.ps1' @{ ActionContext = @{ Permission = @{ Id = 'g1' } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = $user }, @{ Method = 'POST'; Match = 'groups/g1/members'; Status = 403; Body = @{ error = @{ code = 'Authorization_RequestDenied'; message = 'Insufficient privileges' } } }) } {
    param($r) -not $r.Success -and ($r.Audit -match 'Authorization_RequestDenied: Insufficient privileges') -and -not ($r.Audit -match '\{"error"') }
Test-Case 'groups grant: error without JSON body is still reported' 'permissions/groups/grantPermission.ps1' @{ ActionContext = @{ Permission = @{ Id = 'g1' } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = $user }, @{ Method = 'POST'; Match = 'groups/g1/members'; Status = 503; Body = $null }) } {
    param($r) -not $r.Success -and ($r.Audit -match '503') }
Test-Case 'educationalGroups owners grant: already owner = success' 'permissions/educationalGroups/owners/grantPermission.ps1' @{ ActionContext = @{ Permission = @{ Id = 'g1' } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = $user }, @{ Method = 'POST'; Match = 'groups/g1/owners'; Status = 400; Body = @{ error = @{ message = 'One or more added object references already exist for the following modified properties: ''owners''.' } } }) } {
    param($r) $r.Success }
#endregion

#region imports: chunks and $batch
$members = 1..1001 | ForEach-Object { @{ '@odata.type' = '#microsoft.graph.user'; id = "u$_" } }
$batchBody = @{ responses = @(@{ id = '0'; status = 200; body = @{ value = $members } }) }
Test-Case 'groups sub import: 1001 members = 3 separate chunks 500/500/1' 'permissions/groups/subPermissionsImport.ps1' @{ Routes = @(@{ Method = 'GET'; Match = 'v1.0/groups\?'; Body = @{ value = @(@{ id = 'g1'; displayName = 'department_A' }) } }, @{ Method = 'POST'; Match = '\$batch'; Body = $batchBody }) } {
    param($r) $o = @($r.Output); $o.Count -eq 3 -and @($o[0].AccountReferences).Count -eq 500 -and @($o[2].AccountReferences).Count -eq 1 -and $o[0].AccountReferences[0] -eq 'u1' -and $o[1].AccountReferences[0] -eq 'u501' }
Test-Case 'batch: throttled sub-request is retried on its own' 'permissions/groups/subPermissionsImport.ps1' @{ Routes = @(@{ Method = 'GET'; Match = 'v1.0/groups\?'; Body = @{ value = @(@{ id = 'g1'; displayName = 'department_A' }) } }, @{ Method = 'POST'; Match = '\$batch'; Body = @{ responses = @(@{ id = '0'; status = 429; headers = @{ 'Retry-After' = '1' }; body = @{ error = @{ message = 'throttled' } } }) } }, @{ Method = 'GET'; Match = 'groups/g1/members'; Body = @{ value = @(@{ '@odata.type' = '#microsoft.graph.user'; id = 'u1' }) } }) } {
    param($r) @($r.Output).Count -eq 1 -and $r.Output[0].AccountReferences[0] -eq 'u1' -and $r.Errors.Count -eq 0 }
Test-Case 'batch: failed sub-request (403) stops the import' 'permissions/groups/subPermissionsImport.ps1' @{ Routes = @(@{ Method = 'GET'; Match = 'v1.0/groups\?'; Body = @{ value = @(@{ id = 'g1'; displayName = 'department_A' }) } }, @{ Method = 'POST'; Match = '\$batch'; Body = @{ responses = @(@{ id = '0'; status = 403; body = @{ error = @{ message = 'denied' } } }) } }) } {
    param($r) @($r.Output).Count -eq 0 -and ($r.Errors -match 'status \[403\]') }
Test-Case 'batch: deleted object (404) = empty, import continues' 'permissions/groups/importPermission.ps1' @{ Routes = @(@{ Method = 'GET'; Match = 'v1.0/groups\?'; Body = @{ value = @(@{ id = 'g1'; displayName = 'A' }) } }, @{ Method = 'POST'; Match = '\$batch'; Body = @{ responses = @(@{ id = '0'; status = 404; body = @{ error = @{ message = 'gone' } } }) } }) } {
    param($r) $r.Errors.Count -eq 0 }
#endregion

#region teamChannels
$tc = @{ TeamId = 't1'; ChannelId = 'c1'; Role = 'Member' }
Test-Case 'teamChannels grant: already member = success' 'permissions/teamChannels/grantPermission.ps1' @{ ActionContext = @{ Permission = $tc }; Routes = @(@{ Method = 'POST'; Match = 'channels/c1/members'; Status = 409; Body = @{ error = @{ code = 'Conflict'; message = 'already exists' } } }, @{ Method = 'GET'; Match = 'channels/c1/members$'; Body = @{ value = @(@{ id = 'm0'; userId = 'other'; roles = @() }); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/teams/t1/channels/c1/members?page=2' } }, @{ Method = 'GET'; Match = 'page=2'; Body = @{ value = @(@{ id = 'm1'; userId = 'user-1'; roles = @() }) } }) } {
    param($r) $r.Success }
Test-Case 'teamChannels grant: other error (not a member) fails' 'permissions/teamChannels/grantPermission.ps1' @{ ActionContext = @{ Permission = $tc }; Routes = @(@{ Method = 'POST'; Match = 'channels/c1/members'; Status = 400; Body = @{ error = @{ code = 'BadRequest'; message = 'user not in team' } } }, @{ Method = 'GET'; Match = 'channels/c1/members$'; Body = @{ value = @() } }) } {
    param($r) -not $r.Success -and ($r.Audit -match 'granting role.*BadRequest: user not in team') }
Test-Case 'teamChannels grant DryRun = success, no POST' 'permissions/teamChannels/grantPermission.ps1' @{ ActionContext = @{ Permission = $tc; DryRun = $true } } {
    param($r) $r.Success -and -not ($r.Calls -match '^POST') }
Test-Case 'teamChannels revoke finds member on page 2' 'permissions/teamChannels/revokePermission.ps1' @{ ActionContext = @{ Permission = $tc }; Routes = @(@{ Method = 'GET'; Match = 'channels/c1/members$'; Body = @{ value = @(@{ id = 'm0'; userId = 'other'; roles = @() }); '@odata.nextLink' = 'https://graph.microsoft.com/v1.0/teams/t1/channels/c1/members?page=2' } }, @{ Method = 'GET'; Match = 'page=2'; Body = @{ value = @(@{ id = 'm1'; userId = 'user-1'; roles = @() }) } }, @{ Method = 'DELETE'; Match = 'members/m1$'; Body = $null }) } {
    param($r) $r.Success -and ($r.Calls -match '^DELETE .*members/m1') }
Test-Case 'teamChannels revoke DryRun = success, no DELETE' 'permissions/teamChannels/revokePermission.ps1' @{ ActionContext = @{ Permission = $tc; DryRun = $true }; Routes = @(@{ Method = 'GET'; Match = 'channels/c1/members$'; Body = @{ value = @(@{ id = 'm1'; userId = 'user-1'; roles = @() }) } }) } {
    param($r) $r.Success -and -not ($r.Calls -match '^DELETE') }
#endregion

#region account scripts
$data = @{ displayName = 'Test'; employeeId = "o'brien+1&x" }
Test-Case 'create (no Exchange): filter escaped/encoded, no givenName fallback' 'create.ps1' @{ ActionContext = @{ CorrelationValue = "o'brien+1&x"; Data = $data; Configuration = @{ ExchangeOnlineIntegration = $false } }; Routes = @(@{ Method = 'GET'; Match = 'users\?\$filter='; Body = @{ value = @() } }, @{ Method = 'POST'; Match = 'v1.0/users\?'; Body = @{ id = 'new-1' } }) } {
    param($r) $get = @($r.Calls | Where-Object { $_ -like 'GET*filter*' }); $get.Count -eq 1 -and $get[0] -like "*employeeId eq 'o%27%27brien%2B1%26x'*" -and $r.Success }
Test-Case 'enable (Exchange) without mailbox: Entra enabled, Exchange skipped' 'enable.ps1' @{ ActionContext = @{ Operation = 'enable'; Data = @{ accountEnabled = $true; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'False' } }; Configuration = @{ ExchangeOnlineIntegration = $true } }; Exo = @{}; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = @{ id = 'user-1'; accountEnabled = $false } }, @{ Method = 'PATCH'; Match = 'users/user-1'; Body = $null }) } {
    param($r) $r.Success -and ($r.Calls -match '^PATCH') -and ($r.Audit -match 'Enabling Exchange Online skipped') -and -not ($r.Calls -match '^Set-Mailbox') }
Test-Case 'disable DryRun: Set-Mailbox only with -WhatIf' 'disable.ps1' @{ ActionContext = @{ Operation = 'disable'; DryRun = $true; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = 'True' } }; Configuration = @{ ExchangeOnlineIntegration = $true } }; Exo = @{ Mailbox = @{ ExternalDirectoryObjectId = 'user-1'; HiddenFromAddressListsEnabled = $false } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = @{ id = 'user-1' } }) } {
    param($r) $r.Success -and @($r.Calls -match '^Set-Mailbox').Count -eq 1 -and ($r.Calls -match '^Set-Mailbox.*-WhatIf') -and -not ($r.Calls -match '^PATCH') }
Test-Case 'disable: empty HiddenFromAddressListsEnabled is skipped, no error' 'disable.ps1' @{ ActionContext = @{ Operation = 'disable'; Data = @{ accountEnabled = $false; exchangeOnline = @{ HiddenFromAddressListsEnabled = $null } }; Configuration = @{ ExchangeOnlineIntegration = $true } }; Exo = @{ Mailbox = @{ ExternalDirectoryObjectId = 'user-1' } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1'; Body = @{ id = 'user-1' } }, @{ Method = 'PATCH'; Match = 'users/user-1'; Body = $null }) } {
    param($r) $r.Success -and ($r.Calls -match '^Set-Mailbox') }
Test-Case 'update: only manager changed = no "No changes" audit, success' 'update.ps1' @{ ActionContext = @{ Operation = 'update'; ManagerAccount = 'mgr-2'; Data = @{ displayName = 'Test' }; Configuration = @{ updateManagerOnUpdate = $true } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1\?'; Body = @{ id = 'user-1'; displayName = 'Test' } }, @{ Method = 'GET'; Match = 'users/user-1/manager$'; Body = @{ id = 'mgr-1' } }, @{ Method = 'PUT'; Match = 'manager/\$ref'; Body = $null }) } {
    param($r) $r.Success -and ($r.Calls -match '^PUT') -and -not ($r.Audit -match 'No changes') }
Test-Case 'update: nothing changed = "No changes"' 'update.ps1' @{ ActionContext = @{ Operation = 'update'; ManagerAccount = 'mgr-1'; Data = @{ displayName = 'Test' }; Configuration = @{ updateManagerOnUpdate = $true } }; Routes = @(@{ Method = 'GET'; Match = 'users/user-1\?'; Body = @{ id = 'user-1'; displayName = 'Test' } }, @{ Method = 'GET'; Match = 'users/user-1/manager$'; Body = @{ id = 'mgr-1' } }) } {
    param($r) $r.Success -and ($r.Audit -match 'No changes') }
$exoData = @{ displayName = 'Test'; givenName = 'Test'; userPrincipalName = 't@x.nl'; mailNickname = 't'; passwordProfile = @{ password = 'x'; forceChangePasswordNextSignIn = $true }; exchangeOnline = @{ EmailAddresses = @('SMTP:t@x.nl') } }
Test-Case 'create DryRun (Exchange): nothing found = create mailbox (no mailbox is not counted as one)' 'create.ps1' @{ ActionContext = @{ DryRun = $true; CorrelationValue = 'e1'; Data = $exoData; Configuration = @{ ExchangeOnlineIntegration = $true } }; Routes = @(@{ Method = 'GET'; Match = 'users\?\$filter='; Body = @{ value = @() } }) } {
    param($r) $r.Success -and ($r.Info -match '^Actions to be executed: CreateAccountExo') }
Test-Case 'create DryRun (Exchange): account and one mailbox = correlate' 'create.ps1' @{ ActionContext = @{ DryRun = $true; CorrelationValue = 'e1'; Data = $exoData; Configuration = @{ ExchangeOnlineIntegration = $true } }; Exo = @{ Mailbox = @{ ExternalDirectoryObjectId = 'user-1' } }; Routes = @(@{ Method = 'GET'; Match = 'users\?\$filter='; Body = @{ value = @(@{ id = 'user-1'; employeeId = 'e1' }) } }) } {
    param($r) $r.Success -and ($r.Info -match '^Actions to be executed: CorrelateAccount') }
Test-Case 'create DryRun (Exchange): account without mailbox = clear error' 'create.ps1' @{ ActionContext = @{ DryRun = $true; CorrelationValue = 'e1'; Data = $exoData; Configuration = @{ ExchangeOnlineIntegration = $true } }; Routes = @(@{ Method = 'GET'; Match = 'users\?\$filter='; Body = @{ value = @(@{ id = 'user-1'; employeeId = 'e1' }) } }) } {
    param($r) -not $r.Success -and ($r.Audit -match 'no mailbox is associated') }
$coDisableUser = @{ Method = 'GET'; Match = 'users/user-1\?'; Body = @{ id = 'user-1'; userPrincipalName = 'u@x.nl'; accountEnabled = $true; onPremisesSyncEnabled = $null } }
Test-Case 'correlateOnly/disable, enforcement, revoke sessions off: skipped and success (no return at script level)' 'correlateOnly/disable.ps1' @{ ActionContext = @{ Operation = 'disable'; Origin = 'enforcement'; Configuration = @{ revokeSignInSessionsOnDisable = $false } } } {
    param($r) $r.Success -and -not $r.EndedEarly -and $r.Calls.Count -eq 0 }
Test-Case 'correlateOnly/disable, enforcement, revoke sessions on: sessions revoked, not disabled' 'correlateOnly/disable.ps1' @{ ActionContext = @{ Operation = 'disable'; Origin = 'enforcement'; Configuration = @{ revokeSignInSessionsOnDisable = $true } }; Routes = @($coDisableUser, @{ Method = 'POST'; Match = 'revokeSignInSessions'; Body = @{ value = $true } }) } {
    param($r) $r.Success -and -not $r.EndedEarly -and ($r.Calls -match '^POST .*revokeSignInSessions') -and -not ($r.Calls -match '^PATCH') }
Test-Case 'correlateOnly/disable, reconciliation: account disabled' 'correlateOnly/disable.ps1' @{ ActionContext = @{ Operation = 'disable'; Origin = 'reconciliation'; Configuration = @{ revokeSignInSessionsOnDisable = $false } }; Routes = @($coDisableUser, @{ Method = 'PATCH'; Match = 'users/user-1'; Body = $null }) } {
    param($r) $r.Success -and -not $r.EndedEarly -and ($r.Calls -match '^PATCH') }
#endregion

$failed = @($results | Where-Object { -not $_.Pass })
Write-Host ("Entra mock suite: {0} of {1} passed{2}" -f ($results.Count - $failed.Count), $results.Count, $(if ($failed) { " - FAIL: $(($failed.Name) -join '; ')" }))
