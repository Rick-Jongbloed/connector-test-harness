<#
.SYNOPSIS
    Runs all mock scenarios (no tenant needed) for the shared mailbox and Exchange group grant/revoke scripts and checks
    the expected outcome. Output is written to .\results\<timestamp>_Mock\ (mocksuite.log and summary.json).
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online'
)

$runFolder = Join-Path (Join-Path $PSScriptRoot "results") "$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_Mock"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'mocksuite.log'
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    Write-Host $Text -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $Text
}

$sm = Join-Path (Join-Path $RepoPath 'permissions') 'sharedMailboxes'
$grp = Join-Path (Join-Path $RepoPath 'permissions') 'exchangeGroups'
$smGrant = Join-Path $sm 'grantPermission.ps1'
$smRevoke = Join-Path $sm 'revokePermission.ps1'
$grpGrant = Join-Path $grp 'grantPermission.ps1'
$grpRevoke = Join-Path $grp 'revokePermission.ps1'
$fpGrant = Join-Path (Join-Path (Join-Path $RepoPath 'permissions') 'folderPermission') 'grantPermission.ps1'
$oofGrant = Join-Path (Join-Path (Join-Path $RepoPath 'permissions') 'outOfOffice') 'grantPermission.ps1'
$oofRevoke = Join-Path (Join-Path (Join-Path $RepoPath 'permissions') 'outOfOffice') 'revokePermission.ps1'
$regGrant = Join-Path (Join-Path (Join-Path $RepoPath 'permissions') 'regionalConfiguration') 'grantPermission.ps1'
$fpReviewer = @{ Id = '3'; mailboxFolderUser = 'Default'; mailboxFolderAccessRight = 'Reviewer' }
$notFound = "ManagementObjectNotFoundException: object mbx-oid couldn't be found"

# Name, script, permission, scenario, expected Success, expected text in the audit log
$scenarios = @(
    @('grant FA, visible after 2 checks', $smGrant, 'FullAccess', @{ VisibleAfterChecks = 2 }, $true, 'was successful'),
    @('grant SA, first write 503 (retry)', $smGrant, 'SendAs', @{ Fail503 = 1 }, $true, 'was successful'),
    @('grant FA, never visible (deadline)', $smGrant, 'FullAccess', @{ VisibleAfterChecks = 99 }, $false, 'not visible after'),
    @('grant FA, error but already present', $smGrant, 'FullAccess', @{ InitiallyPresent = $true; WriteErrorText = 'Some cmdlet error' }, $true, 'already present'),
    @('grant FA, error and not present', $smGrant, 'FullAccess', @{ WriteErrorText = 'The user has no mailbox' }, $false, 'no mailbox'),
    @('grant SendOnBehalf', $smGrant, 'SendOnBehalf', @{}, $true, 'was successful'),
    @('revoke SA, visible after 1 check', $smRevoke, 'SendAs', @{ InitiallyPresent = $true; VisibleAfterChecks = 1 }, $true, 'was successful'),
    @('revoke FA, mailbox removed', $smRevoke, 'FullAccess', @{ InitiallyPresent = $true; WriteErrorText = $notFound }, $true, 'no longer exists'),
    @('revoke FA, already removed', $smRevoke, 'FullAccess', @{ WriteErrorText = "Can't remove the access control entry" }, $true, 'already removed'),
    @('revoke SendOnBehalf', $smRevoke, 'SendOnBehalf', @{ InitiallyPresent = $true }, $true, 'was successful'),
    @('grant FA, connection error (no retry, fails)', $smGrant, 'FullAccess', @{ ConnError = 1 }, $false, 'sending the request'),
    @('revoke SendOnBehalf, connection error (no retry, fails)', $smRevoke, 'SendOnBehalf', @{ InitiallyPresent = $true; ConnError = 1 }, $false, 'sending the request'),
    @('grant SA, grant not processed (fails, HelloID retries)', $smGrant, 'SendAs', @{ IgnoreWrites = 1 }, $false, 'not visible after'),
        @('revoke SA, revoke not processed (fails, HelloID retries)', $smRevoke, 'SendAs', @{ InitiallyPresent = $true; IgnoreWrites = 1 }, $false, 'still visible after'),
    @('group grant', $grpGrant, 'x', @{}, $true, 'was successful'),
    @('group grant, already member', $grpGrant, 'x', @{ WriteErrorText = 'MemberAlreadyExistsException: The recipient is already a member of the group' }, $true, 'already a member'),
    @('group grant, 503 x5 (gives up)', $grpGrant, 'x', @{ Fail503 = 5 }, $false, 'Service Unavailable'),
    @('group grant, connection error (no retry, fails)', $grpGrant, 'x', @{ ConnError = 1 }, $false, 'sending the request'),
    @('group grant, account reference with spaces (trimmed)', $grpGrant, 'x', @{ AccountReference = ' user-oid ' }, $true, 'account reference [user-oid] was successful'),
    @('group grant, empty account reference', $grpGrant, 'x', @{ AccountReference = '   ' }, $false, 'account reference could not be found'),
    @('group revoke, DryRun (no change)', $grpRevoke, 'x', @{ DryRun = $true }, $true, 'was successful'),
    @('folder permission grant Reviewer', $fpGrant, 'x', @{ PermissionReference = $fpReviewer }, $true, 'has [Reviewer] on folder [Agenda]'),
    @('folder permission, no calendar folder', $fpGrant, 'x', @{ PermissionReference = $fpReviewer; NoCalendar = $true }, $false, 'No calendar folder'),
    @('folder permission, no access right', $fpGrant, 'x', @{ PermissionReference = @{ Id = '9'; mailboxFolderUser = 'Default' } }, $false, 'no mailboxFolderUser or mailboxFolderAccessRight'),
    @('out of office grant (disable)', $oofGrant, 'x', @{ PermissionReference = @{ Id = 'OutOfOffice' } }, $true, 'Out Of Office reply disabled'),
    @('out of office revoke (enable)', $oofRevoke, 'x', @{ PermissionReference = @{ Id = 'OutOfOffice' }; OutOfOfficeReply = "Afwezig`nGroet" }, $true, 'Out Of Office reply enabled'),
    @('out of office revoke, no message configured', $oofRevoke, 'x', @{ PermissionReference = @{ Id = 'OutOfOffice' } }, $false, 'OutOfOfficeReply'),
    @('out of office revoke, DryRun', $oofRevoke, 'x', @{ PermissionReference = @{ Id = 'OutOfOffice' }; OutOfOfficeReply = 'x'; DryRun = $true }, $true, 'was successful'),
    @('regional configuration NL', $regGrant, 'x', @{ PermissionReference = @{ Id = 'MailboxRegionalConfiguration-NL' } }, $true, 'language [nl-NL]'),
    @('regional configuration, unknown id', $regGrant, 'x', @{ PermissionReference = @{ Id = 'MailboxRegionalConfiguration-XX' } }, $false, 'No regional configuration defined'),
    @('folder permission, write 503 (retry)', $fpGrant, 'x', @{ PermissionReference = $fpReviewer; Fail503 = 1 }, $true, 'was successful'),
    @('group revoke, not a member', $grpRevoke, 'x', @{ WriteErrorText = "MemberNotFoundException: user isn't a member of the group" }, $true, 'Skipped'),
    @('group revoke, other error', $grpRevoke, 'x', @{ WriteErrorText = 'Access denied' }, $false, 'Access denied')
)

$scenarioResults = foreach ($scenario in $scenarios) {
    $name, $script, $permission, $setup, $expectedSuccess, $expectedText = $scenario
    $expectation = if ($expectedSuccess) { 'verwacht: succes' } else { 'verwacht: FOUT, dit scenario test de foutafhandeling' }
    Write-Log "=== $name ($expectation)" 'Cyan'
    $displayName = if ($script -like '*exchangeGroups*') { 'Exchange group - Test' } else { $null }
    & (Join-Path $PSScriptRoot 'Invoke-Test.ps1') -Script $script -Permission $permission -Scenario $setup -PermissionDisplayName $displayName | ForEach-Object { Write-Log "$_" }
    $actual = $global:lastMockResult
    $pass = $actual.Success -eq $expectedSuccess -and ((($actual.AuditLogs -join ' ').Contains($expectedText)))
    $badAnchor = @($actual.Calls | Where-Object { $_ -like '*anchorOK=False*' }).Count
    if ($name -eq 'folder permission grant Reviewer' -and -not @($actual.Calls | Where-Object { $_ -like 'Set-MailboxFolderPermission identity=user-oid:\Agenda state=Reviewer*' }).Count) { $pass = $false; Write-Log '  Set-MailboxFolderPermission not called with user-oid:\Agenda / Reviewer' 'Red' }
    if ($name -eq 'out of office grant (disable)' -and -not @($actual.Calls | Where-Object { $_ -like 'Set-MailboxAutoReplyConfiguration identity=user-oid state=Disabled*' }).Count) { $pass = $false; Write-Log '  AutoReplyState Disabled not sent' 'Red' }
    if ($name -eq 'out of office revoke (enable)' -and -not @($actual.Calls | Where-Object { $_ -like 'Set-MailboxAutoReplyConfiguration identity=user-oid state=Enabled*' }).Count) { $pass = $false; Write-Log '  AutoReplyState Enabled not sent' 'Red' }
    if ($setup.DryRun -and @($actual.Calls | Where-Object { $_ -match '^(Add|Remove|Set)-' }).Count) { $pass = $false; Write-Log '  DryRun made a write call' 'Red' }
    if ($setup.ContainsKey('AccountReference') -and @($actual.Calls | Where-Object { $_ -match 'member=' -and $_ -notmatch 'member=user-oid ' }).Count) { $pass = $false; Write-Log '  Member was not the trimmed account reference' 'Red' }
    if ($badAnchor) { $pass = $false; Write-Log "  $badAnchor call(s) with a wrong X-AnchorMailbox" 'Red' }
    Write-Log "  => $(if ($pass) { 'PASS' } else { 'FAIL' }) (expected Success=$expectedSuccess and '$expectedText')" $(if ($pass) { 'Green' } else { 'Red' })
    [pscustomobject]@{ Scenario = $name; Pass = $pass; Success = $actual.Success; ExpectedSuccess = $expectedSuccess; AuditLogs = $actual.AuditLogs; Calls = $actual.Calls.Count }
}

$scenarioResults = @($scenarioResults)
$scenarioResults | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath (Join-Path $runFolder 'summary.json')
$failed = @($scenarioResults | Where-Object { -not $_.Pass })
Write-Log ''
Write-Log "Mock suite: $($scenarioResults.Count - $failed.Count) of $($scenarioResults.Count) scenarios passed" $(if ($failed.Count) { 'Red' } else { 'Green' })
$failed | ForEach-Object { Write-Log "  FAIL: $($_.Scenario)" 'Red' }
Write-Log "Results: $runFolder"
if ($failed.Count) { exit 1 }
