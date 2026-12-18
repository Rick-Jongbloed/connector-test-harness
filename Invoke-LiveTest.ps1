<#
.SYNOPSIS
    Live test of the Exchange Online permission scripts (shared mailboxes and Exchange groups) against a real tenant,
    outside HelloID. The HelloID $actionContext / $outputContext are built by this script; only the Configuration is
    read from actionContext.json (HelloID preview format).

.DESCRIPTION
    Modes:
      Discover    Lists shared mailboxes, Exchange groups and user mailboxes (with ids), to fill testinput.json. Read-only.
      Import      Runs permissions.ps1 and importPermission.ps1 for shared mailboxes and Exchange groups. Read-only.
      Functional  Per permission (Full Access, Send As, Send on Behalf) and per group: grant, grant again, revoke,
                  revoke again (idempotency). Uses the first user and first shared mailbox from testinput.json.
      Bulk        Like Remco's test: every user x every shared mailbox x Full Access, Send As and Send on Behalf (-SkipSendOnBehalf for FA/SA only). Grant all, wait,
                  independent check via importPermission.ps1, revoke all, wait, independent check again.
      BulkGroups  Every user x every group in testinput.json: add all, wait, independent check via
                  exchangeGroups/importPermission.ps1, remove all, wait, independent check again.
      All         Import + Functional + Bulk.
      Full        Long unattended run: import snapshot (before) + Bulk + BulkGroups + import snapshot (after),
                  and a comparison of before and after (the tenant must be back in its original state).

    Results are written to .\results\<timestamp>\ (results.jsonl per action, summary.json, console.log).
    Secrets from the configuration are never written.

.EXAMPLE
    pwsh .\Invoke-LiveTest.ps1 -Mode Discover
    pwsh .\Invoke-LiveTest.ps1 -Mode Functional
    pwsh .\Invoke-LiveTest.ps1 -Mode Bulk -BulkRounds 2
#>
[CmdletBinding()]
param(
    [ValidateSet('Discover', 'Import', 'Functional', 'Bulk', 'BulkGroups', 'All', 'Full')]
    [string]$Mode = 'Discover',

    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',

    [string]$ActionContextPath = '',

    [string]$TestInputPath = '',

    # Number of grant-all / revoke-all rounds in Bulk mode (also used for BulkGroups)
    [int]$BulkRounds = 1,

    # Send on Behalf is part of Bulk/Full by default; use this switch to test Full Access and Send As only
    [switch]$SkipSendOnBehalf,

    # Bulk: test only these permissions instead of FullAccess, SendAs and SendOnBehalf, e.g. -OnlyPermissions SendAs
    [ValidateSet('FullAccess', 'SendAs', 'SendOnBehalf')]
    [string[]]$OnlyPermissions,

    # Bulk: order of the actions. MailboxFirst = all users on mailbox 1, then mailbox 2 (consecutive writes on the same
    # mailbox, like a business rule for a department). UserFirst = user 1 on all mailboxes, then user 2 (the same mailbox
    # is written again only after one action on every other mailbox).
    [ValidateSet('MailboxFirst', 'UserFirst')]
    [string]$Order = 'MailboxFirst',

    # Log every Exchange Admin API call (time, cmdlet, status, duration and the routing/diagnostic response headers) to api.jsonl
    [switch]$LogApiCalls,

    # Routing test (test only, the connector scripts are not changed): System = X-AnchorMailbox of the connector
    # (APP:SystemMailbox{...}@tenant). Mailbox = X-AnchorMailbox 'Oid:<shared mailbox id>@<tenant id>' for every call
    # with a shared mailbox as Identity, so Exchange routes to the server of that mailbox.
    [ValidateSet('System', 'Mailbox')]
    [string]$AnchorMode = 'System',

    # Routing test (test only): also send 'X-PreferServerAffinity: true', like the ExchangeOnlineManagement module
    [switch]$PreferServerAffinity,

    # Fallback test (test only, emulates a possible connector change): after a successful Send As action, wait until the
    # change is visible via ANOTHER backend server (Get-RecipientPermission with X-AnchorMailbox 'Oid:<mailbox>@<tenant>')
    # before the next action starts. Not visible before 28 seconds after the start of the action = the action fails
    # (in HelloID: error + retry).
    [switch]$CrossServerConfirm,

    # Paging test (test only): ask Exchange for small pages ('Prefer: odata.maxpagesize=<n>') on every call, also in the
    # sub-requests of a $batch, so the connector scripts must follow @odata.nextLink to get everything. 0 = off.
    [int]$TestPageSize = 0,

    # Wait time before the independent state check (via importPermission.ps1) in Bulk mode
    [int]$StateCheckDelaySeconds = 60,

    # Skip the confirmation before changing permissions in the tenant
    [switch]$Force,

    # Limit the test objects from testinput.json (0 = all), e.g. for a small trial run
    [int]$MaxUsers = 0,
    [int]$MaxSharedMailboxes = 0,
    [int]$MaxGroups = 0
)

# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }

# Windows PowerShell 5.1 does not always use TLS 1.2 by default
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

$ErrorActionPreference = 'Stop'

#region helpers
function Read-HelloIDJson {
    # HelloID preview output is wrapped in parentheses: ({ ... })
    param([string]$Path)
    $text = (Get-Content -LiteralPath $Path -Raw).Trim()
    if ($text.StartsWith('(')) { $text = $text.Substring(1) }
    if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
    $text | ConvertFrom-Json
}

function Write-Log {
    param([string]$Message, [string]$Color = 'Gray')
    $line = "$(Get-Date -Format 'HH:mm:ss') $Message"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $script:consoleLogPath -Value $line
}

function New-PermissionActionContext {
    param(
        [string]$Operation,
        [string]$AccountReference,
        [hashtable]$Permission,
        [string]$PermissionDisplayName
    )
    [pscustomobject]@{
        Configuration         = $script:configuration
        DryRun                = $false
        Origin                = 'enforcement'
        Operation             = $Operation
        PermissionDisplayName = $PermissionDisplayName
        References            = [pscustomobject]@{
            Account    = $AccountReference
            Permission = [pscustomobject]$Permission
        }
    }
}

function New-ListActionContext {
    param([string]$Operation)
    [pscustomobject]@{
        Configuration = $script:configuration
        DryRun        = $false
        Origin        = 'enforcement'
        Operation     = $Operation
        References    = [pscustomobject]@{}
    }
}

function Invoke-ConnectorScript {
    # Runs a connector script in its own scope with $actionContext / $outputContext, like HelloID does
    param(
        [string]$ScriptPath,
        [object]$ActionContext,
        # List and import scripts do not set $outputContext.Success; they succeed when no errors are written
        [switch]$ReadOnly
    )

    # Same shape as $outputContext in test/debugStart.ps1 of the HelloID V2 template
    $outputContext = [pscustomobject]@{
        Data              = $null
        PreviousData      = $null
        AuditLogs         = [System.Collections.Generic.List[object]]::new()
        AccountReference  = $null
        Success           = $null
        Permissions       = [System.Collections.Generic.List[object]]::new()
        AccountCorrelated = $false
    }
    $personContext = $script:personContext

    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $stream = & {
        param($actionContext, $outputContext, $personContext, $__scriptPath)
        # Information records are captured by *>&1 also with 'SilentlyContinue' (they are not shown twice)
        $InformationPreference = 'SilentlyContinue'
        $WarningPreference = 'Continue'
        $ErrorActionPreference = 'Continue'
        . $__scriptPath
    } $ActionContext $outputContext $personContext $ScriptPath *>&1
    $stopwatch.Stop()

    $information = @($stream | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { "$($_.MessageData)" })
    $warnings = @($stream | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
    $errors = @($stream | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { "$_" })
    $output = @($stream | Where-Object {
            $_ -isnot [System.Management.Automation.InformationRecord] -and
            $_ -isnot [System.Management.Automation.WarningRecord] -and
            $_ -isnot [System.Management.Automation.ErrorRecord] -and
            $_ -isnot [System.Management.Automation.VerboseRecord] -and
            $_ -isnot [System.Management.Automation.DebugRecord]
        })

    $checks = $null
    $checkLine = $information | Where-Object { $_ -match 'after (\d+) check' } | Select-Object -Last 1
    if ($checkLine -and $checkLine -match 'after (\d+) check') { $checks = [int]$Matches[1] }
    $errorChecks = $warnings + $information | Where-Object { $_ -match 'not visible after (\d+) checks|still visible after (\d+) checks' }

    $success = [bool]$outputContext.Success
    if ($ReadOnly) {
        $success = $errors.Count -eq 0 -and -not ($outputContext.AuditLogs | Where-Object IsError)
    }

    [pscustomobject]@{
        Success     = $success
        DurationSec = [math]::Round($stopwatch.Elapsed.TotalSeconds, 1)
        Over30Sec   = $stopwatch.Elapsed.TotalSeconds -gt 30
        Retries     = @($warnings | Where-Object { $_ -match 'failed \(attempt' }).Count
        Checks      = $checks
        AuditLogs   = @($outputContext.AuditLogs | ForEach-Object { "$(if ($_.IsError) { 'ERROR: ' })$($_.Message)" })
        Information = $information
        Warnings    = $warnings
        Errors      = $errors
        Permissions = @($outputContext.Permissions)
        Output      = $output
    }
}

function Add-Result {
    param([string]$Test, [string]$Step, [hashtable]$Target, [object]$Run)
    $record = [ordered]@{
        Time        = (Get-Date).ToString('s')
        Test        = $Test
        Step        = $Step
        Target      = $Target
        Success     = $Run.Success
        DurationSec = $Run.DurationSec
        Over30Sec   = $Run.Over30Sec
        ConfirmMs   = $Run.ConfirmMs
        ConfirmBE   = $Run.ConfirmBE
        Retries     = $Run.Retries
        Checks      = $Run.Checks
        AuditLogs   = $Run.AuditLogs
        Warnings    = $Run.Warnings
        Errors      = $Run.Errors
    }
    $script:results.Add([pscustomobject]$record)
    Add-Content -LiteralPath $script:resultsPath -Value ($record | ConvertTo-Json -Depth 6 -Compress)

    $color = if (-not $Run.Success) { 'Red' } elseif ($Run.Over30Sec -or $Run.Retries -gt 0) { 'Yellow' } else { 'Green' }
    $targetText = ($Target.GetEnumerator() | Sort-Object Name | ForEach-Object { "$($_.Name)=$($_.Value)" }) -join ' '
    Write-Log ("{0,-10} {1,-14} {2,-6} {3,5}s retries={4} checks={5} | {6}" -f $Test, $Step, $(if ($Run.Success) { 'OK' } else { 'FAILED' }), $Run.DurationSec, $Run.Retries, $Run.Checks, $targetText) $color
    if (-not $Run.Success) {
        $Run.AuditLogs | ForEach-Object { Write-Log "    $_" 'Red' }
    }
}

if ($LogApiCalls -or $AnchorMode -eq 'Mailbox' -or $PreferServerAffinity -or $CrossServerConfirm -or $TestPageSize -gt 0) {
    # Overrides Invoke-RestMethod for the dot-sourced connector scripts. The call itself is unchanged; the routing and
    # diagnostic response headers (which backend server handled the call) are written to api.jsonl.
    # Request headers (Authorization) and response bodies are not logged.
    function Invoke-RestMethod {
        [CmdletBinding()]
        param($Uri, $Method, $Headers, $ContentType, $Body, $TimeoutSec, [switch]$UseBasicParsing)
        $parameters = @{} + $PSBoundParameters
        if ("$Uri" -notlike '*outlook.office365.com*') {
            return Microsoft.PowerShell.Utility\Invoke-RestMethod @parameters
        }
        # Keep the bearer token of the connector for the cross-server confirmation of the harness (memory only, not logged)
        if ($Headers -is [hashtable] -and $Headers['Authorization']) { $script:lastAuthorization = $Headers['Authorization'] }
        $cmdlet = $null
        $cmdletParameters = $null
        try {
            if ($Body -is [byte[]]) {
                $json = [System.Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json
                $cmdlet = $json.CmdletInput.CmdletName
                $cmdletParameters = $json.CmdletInput.Parameters
                if (-not $cmdlet -and $json.requests) { $cmdlet = "batch($(@($json.requests).Count))" }
            }
        }
        catch {
            Write-Verbose "Could not read the request body: $($_.Exception.Message)"
        }
        # Routing test: change only the routing headers of this request (on a copy of the connector's headers)
        if ($Headers -is [hashtable] -and ($AnchorMode -eq 'Mailbox' -or $PreferServerAffinity -or $TestPageSize -gt 0)) {
            $requestHeaders = $Headers.Clone()
            if ($TestPageSize -gt 0) {
                $requestHeaders['Prefer'] = "odata.maxpagesize=$TestPageSize"
                if ("$Uri" -like '*`$batch' -and $Body -is [byte[]]) {
                    # Objects instead of -AsHashtable, which Windows PowerShell 5.1 does not have
                    $batchBody = [System.Text.Encoding]::UTF8.GetString($Body) | ConvertFrom-Json
                    foreach ($subRequest in @($batchBody.requests)) {
                        if ($null -eq $subRequest.headers) { $subRequest | Add-Member -NotePropertyName headers -NotePropertyValue ([pscustomobject]@{}) -Force }
                        $subRequest.headers | Add-Member -NotePropertyName Prefer -NotePropertyValue "odata.maxpagesize=$TestPageSize" -Force
                    }
                    $parameters['Body'] = [System.Text.Encoding]::UTF8.GetBytes(($batchBody | ConvertTo-Json -Depth 20 -Compress))
                }
            }
            $identity = "$($cmdletParameters.Identity)"
            if ($AnchorMode -eq 'Mailbox' -and $identity -match '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$') {
                $requestHeaders['X-AnchorMailbox'] = "Oid:$($identity)@$($script:configuration.TenantID)"
            }
            if ($PreferServerAffinity) {
                $requestHeaders['X-PreferServerAffinity'] = 'true'
            }
            $parameters['Headers'] = $requestHeaders
        }
        if (-not $LogApiCalls) {
            return Microsoft.PowerShell.Utility\Invoke-RestMethod @parameters
        }
        $responseHeaders = $null
        $status = $null
        $callError = $null
        $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        try {
            # -ResponseHeadersVariable does not exist in Windows PowerShell 5.1: there the response headers are not logged
            if ($PSVersionTable.PSEdition -eq 'Core') { $result = Microsoft.PowerShell.Utility\Invoke-RestMethod @parameters -ResponseHeadersVariable 'responseHeaders' }
            else { $result = Microsoft.PowerShell.Utility\Invoke-RestMethod @parameters }
            $status = 200
        }
        catch {
            $callError = $_
            if ($null -ne $_.Exception.Response) {
                $status = [int]$_.Exception.Response.StatusCode
                $responseHeaders = @{}
                $errorHeaders = $_.Exception.Response.Headers
                if ($errorHeaders -is [System.Net.WebHeaderCollection]) {
                    # Windows PowerShell 5.1: HttpWebResponse headers
                    foreach ($key in $errorHeaders.AllKeys) { $responseHeaders[$key] = @($errorHeaders[$key]) }
                }
                else {
                    foreach ($header in $errorHeaders) { $responseHeaders[$header.Key] = @($header.Value) }
                }
            }
        }
        $stopwatch.Stop()
        try {
            $selectedHeaders = [ordered]@{}
            if ($responseHeaders) {
                foreach ($key in @($responseHeaders.Keys)) {
                    if ($key -match '^(x-|request-id$|client-request-id$)' -and $key -notmatch 'cookie') {
                        $selectedHeaders[$key] = (@($responseHeaders[$key]) -join ',')
                    }
                }
            }
            $record = [ordered]@{
                Time       = (Get-Date).ToString('o')
                Action     = $script:currentAction
                Cmdlet     = $cmdlet
                Identity   = $cmdletParameters.Identity
                Trustee    = $(if ($cmdletParameters.Trustee) { $cmdletParameters.Trustee } else { $cmdletParameters.User })
                Endpoint   = ([uri]"$Uri").AbsolutePath -replace '/[0-9a-fA-F-]{36}/', '/{tenant}/'
                Anchor     = $(if ($parameters['Headers'] -is [hashtable]) { "$($parameters['Headers']['X-AnchorMailbox'])" -replace '@[0-9a-fA-F-]{36}$', '@{tenant}' })
                Affinity   = $(if ($parameters['Headers'] -is [hashtable]) { $parameters['Headers']['X-PreferServerAffinity'] })
                Status     = $status
                DurationMs = $stopwatch.ElapsedMilliseconds
                Error      = $(if ($callError) { $callError.Exception.Message })
                Headers    = $selectedHeaders
            }
            Add-Content -LiteralPath $script:apiLogPath -Value ($record | ConvertTo-Json -Depth 4 -Compress)
        }
        catch {
            Write-Verbose "Could not log the API call: $($_.Exception.Message)"
        }
        if ($callError) { throw $callError }
        $result
    }
}

function Invoke-SharedMailboxAction {
    param([string]$Test, [string]$Step, [ValidateSet('grant', 'revoke')][string]$Operation, [object]$Mailbox, [object]$User, [string]$Permission)
    $script:currentAction = "$Test $Step $Permission $($Mailbox.Name) $($User.Name)"
    $scriptPath = Join-Path $script:sharedMailboxesPath "$($Operation)Permission.ps1"
    $context = New-PermissionActionContext -Operation $Operation -AccountReference $User.Id `
        -Permission @{ Id = $Mailbox.Id; Permission = $Permission } `
        -PermissionDisplayName "Shared Mailbox - $($Mailbox.Name) - $Permission"
    $run = Invoke-ConnectorScript -ScriptPath $scriptPath -ActionContext $context
    if ($CrossServerConfirm -and $Permission -eq 'SendAs' -and $run.Success -and $script:lastAuthorization) {
        $run = Confirm-CrossServer -Run $run -Mailbox $Mailbox -User $User -ExpectedPresent ($Operation -eq 'grant')
    }
    Add-Result -Test $Test -Step $Step -Target @{ Mailbox = $Mailbox.Name; User = $User.Name; Permission = $Permission } -Run $run
    $run
}

function Confirm-CrossServer {
    # Polls Get-RecipientPermission via the Oid anchor of the mailbox (another backend server than the System anchor of
    # the connector) until the Send As change is visible there, at most until 28 seconds after the start of the action.
    param([object]$Run, [object]$Mailbox, [object]$User, [bool]$ExpectedPresent)
    $deadline = [datetime]::UtcNow.AddSeconds(28 - $Run.DurationSec)
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $uri = "https://outlook.office365.com/adminapi/beta/$($script:configuration.TenantID)/InvokeCommand?`$select=Trustee,AccessRights,AccessControlType,IsInherited"
    $body = @{ CmdletInput = @{ CmdletName = 'Get-RecipientPermission'; Parameters = @{ Identity = $Mailbox.Id; Trustee = $User.Id; ErrorAction = 'Stop' } } } | ConvertTo-Json -Depth 5 -Compress
    $confirmed = $false
    $servers = [System.Collections.Generic.HashSet[string]]::new()
    $polls = 0
    while ([datetime]::UtcNow -lt $deadline) {
        $polls++
        $headers = @{
            Authorization       = $script:lastAuthorization
            Accept              = 'application/json'
            'X-AnchorMailbox'   = "Oid:$($Mailbox.Id)@$($script:configuration.TenantID)"
            'client-request-id' = [guid]::NewGuid().ToString()
        }
        try {
            $responseHeaders = $null
            $response = Microsoft.PowerShell.Utility\Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 10 -ResponseHeadersVariable 'responseHeaders'
            [void]$servers.Add((("$($responseHeaders['X-CalculatedBETarget'])" -split '[.,]')[0]).ToUpper())
            $present = @($response.value | Where-Object { $_.AccessRights -contains 'SendAs' -and "$($_.AccessControlType)" -notin 'Deny', '1' -and -not $_.IsInherited }).Count -gt 0
            if ($present -eq $ExpectedPresent) { $confirmed = $true; break }
        }
        catch {
            Write-Log "    cross-server confirm poll failed: $($_.Exception.Message)" 'Yellow'
        }
        Start-Sleep -Milliseconds 500
    }
    $stopwatch.Stop()
    $Run.DurationSec = [math]::Round($Run.DurationSec + $stopwatch.Elapsed.TotalSeconds, 1)
    $Run.Over30Sec = $Run.DurationSec -gt 30
    $Run | Add-Member -NotePropertyName ConfirmMs -NotePropertyValue $(if ($confirmed) { [int]$stopwatch.Elapsed.TotalMilliseconds } else { $null }) -Force
    $Run | Add-Member -NotePropertyName ConfirmBE -NotePropertyValue (@($servers) -join ',') -Force
    if (-not $confirmed) {
        $Run.Success = $false
        $Run.AuditLogs = @($Run.AuditLogs) + "ERROR: cross-server confirm: change not visible via another backend server within 28 seconds after $polls polls (HelloID would retry)"
    }
    $Run
}

function Invoke-GroupAction {
    param([string]$Test, [string]$Step, [ValidateSet('grant', 'revoke')][string]$Operation, [object]$Group, [object]$User)
    $scriptPath = Join-Path $script:exchangeGroupsPath "$($Operation)Permission.ps1"
    $context = New-PermissionActionContext -Operation $Operation -AccountReference $User.Id `
        -Permission @{ Id = $Group.Id } -PermissionDisplayName "Exchange group - $($Group.Name)"
    $run = Invoke-ConnectorScript -ScriptPath $scriptPath -ActionContext $context
    Add-Result -Test $Test -Step $Step -Target @{ Group = $Group.Name; User = $User.Name } -Run $run
    $run
}

function Get-SharedMailboxPermissionState {
    # Independent check: runs importPermission.ps1 and returns a set of 'mailboxId|permission|accountId'
    $run = Invoke-ConnectorScript -ScriptPath (Join-Path $script:sharedMailboxesPath 'importPermission.ps1') -ActionContext (New-ListActionContext -Operation 'import') -ReadOnly
    Add-Result -Test 'StateCheck' -Step 'import' -Target @{ Script = 'sharedMailboxes/importPermission.ps1' } -Run $run
    $state = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($permission in $run.Output) {
        foreach ($account in @($permission.AccountReferences)) {
            [void]$state.Add("$($permission.PermissionReference.Id)|$($permission.PermissionReference.Permission)|$account")
        }
    }
    , $state
}

function Get-GroupMembershipState {
    # Independent check: runs exchangeGroups/importPermission.ps1 and returns a set of 'groupGuid|accountId'
    $run = Invoke-ConnectorScript -ScriptPath (Join-Path $script:exchangeGroupsPath 'importPermission.ps1') -ActionContext (New-ListActionContext -Operation 'import') -ReadOnly
    Add-Result -Test 'StateCheck' -Step 'import-groups' -Target @{ Script = 'exchangeGroups/importPermission.ps1' } -Run $run
    $state = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($permission in $run.Output) {
        foreach ($account in @($permission.AccountReferences)) {
            [void]$state.Add("$($permission.PermissionReference.Id)|$account")
        }
    }
    , $state
}

function Get-ImportSnapshot {
    # Runs the list and import scripts of shared mailboxes and Exchange groups, saves the output and returns all
    # assignments as a set of strings ('sm|mailboxId|permission|accountId' and 'grp|groupGuid|accountId')
    param([string]$Label)
    $snapshot = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($item in @(
            @{ Folder = $script:sharedMailboxesPath; Name = 'sharedMailboxes' },
            @{ Folder = $script:exchangeGroupsPath; Name = 'exchangeGroups' })) {
        foreach ($scriptName in 'permissions.ps1', 'importPermission.ps1') {
            $run = Invoke-ConnectorScript -ScriptPath (Join-Path $item.Folder $scriptName) -ActionContext (New-ListActionContext -Operation 'import') -ReadOnly
            Add-Result -Test "Import-$Label" -Step "$($item.Name)/$scriptName" -Target @{ Script = $scriptName } -Run $run
            $items = if ($scriptName -eq 'permissions.ps1') { $run.Permissions } else { $run.Output }
            Write-Log "    $(@($items).Count) items"
            $items | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $script:runFolder "import-$Label-$($item.Name)-$($scriptName -replace '\.ps1$').json")
            if ($scriptName -eq 'importPermission.ps1') {
                foreach ($permission in $items) {
                    foreach ($account in @($permission.AccountReferences)) {
                        if ($item.Name -eq 'sharedMailboxes') {
                            [void]$snapshot.Add("sm|$($permission.PermissionReference.Id)|$($permission.PermissionReference.Permission)|$account")
                        }
                        else {
                            [void]$snapshot.Add("grp|$($permission.PermissionReference.Id)|$account")
                        }
                    }
                }
            }
        }
    }
    , $snapshot
}

function Confirm-Changes {
    param([string]$Description)
    if ($Force) { return }
    Write-Host ''
    Write-Host $Description -ForegroundColor Cyan
    $answer = Read-Host 'Type "ja" to continue'
    if ($answer -ne 'ja') { throw 'Cancelled by user' }
}
#endregion helpers

#region setup
$configuration = (Read-HelloIDJson -Path $ActionContextPath).Configuration
foreach ($field in 'TenantID', 'AppId', 'AppCertificateBase64String', 'AppCertificatePassword') {
    if ([string]::IsNullOrEmpty($configuration.$field)) { throw "Configuration.$field is missing in $ActionContextPath" }
}

$sharedMailboxesPath = Join-Path $RepoPath 'permissions\sharedMailboxes'
$exchangeGroupsPath = Join-Path $RepoPath 'permissions\exchangeGroups'
foreach ($path in $sharedMailboxesPath, $exchangeGroupsPath) {
    if (-not (Test-Path -LiteralPath $path)) { throw "Folder not found: $path" }
}

$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_$Mode"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
# Unexpected (unhandled) errors are also written to console.log
trap {
    Write-Log "FATAL: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    break
}

# Permission scripts in this connector do not use $personContext; a minimal person like the V2 template demoPerson.json
$personContext = [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'livetest'; DisplayName = 'Live test person' } }
$resultsPath = Join-Path $runFolder 'results.jsonl'
$apiLogPath = Join-Path $runFolder 'api.jsonl'
$lastAuthorization = $null
$currentAction = $null
$consoleLogPath = Join-Path $runFolder 'console.log'
$results = [System.Collections.Generic.List[object]]::new()
$stateMismatches = [System.Collections.Generic.List[object]]::new()

$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null)
$commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Mode $Mode | tenant $($configuration.TenantID) | repo $branch@$commit | results $runFolder" 'Cyan'
if ($AnchorMode -ne 'System' -or $PreferServerAffinity) {
    Write-Log "ROUTING TEST: AnchorMode=$AnchorMode, PreferServerAffinity=$([bool]$PreferServerAffinity) (headers changed by the harness, not by the connector)" 'Yellow'
}
if ($TestPageSize -gt 0) {
    Write-Log "PAGING TEST: every call asks for pages of at most $TestPageSize item(s) (Prefer header set by the harness)" 'Yellow'
}
if ($CrossServerConfirm) {
    Write-Log 'FALLBACK TEST: CrossServerConfirm (after each Send As action the harness waits until another backend server shows the change, max 28 s per action)' 'Yellow'
}

$testInput = $null
if ($Mode -in 'Functional', 'Bulk', 'BulkGroups', 'All', 'Full') {
    if (-not (Test-Path -LiteralPath $TestInputPath)) {
        throw "testinput.json not found ($TestInputPath). Run -Mode Discover first and copy the test objects from discovered.json into testinput.json (see testinput.example.json)."
    }
    $testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
    if ($MaxUsers -gt 0) { $testInput.Users = @($testInput.Users | Select-Object -First $MaxUsers) }
    if ($MaxSharedMailboxes -gt 0) { $testInput.SharedMailboxes = @($testInput.SharedMailboxes | Select-Object -First $MaxSharedMailboxes) }
    if ($MaxGroups -gt 0) { $testInput.Groups = @($testInput.Groups | Select-Object -First $MaxGroups) }
    Write-Log "Test objects: $(@($testInput.Users).Count) users, $(@($testInput.SharedMailboxes).Count) shared mailboxes, $(@($testInput.Groups).Count) groups" 'Cyan'
    foreach ($list in 'Users', 'SharedMailboxes') {
        if (@($testInput.$list).Count -eq 0) { throw "testinput.json: '$list' is empty" }
    }
}
#endregion setup

if ($Mode -in 'Bulk', 'BulkGroups', 'All', 'Full') {
    # Keep the computer awake during a long run (resets automatically when this process ends)
    try {
        Add-Type -Namespace LiveTest -Name Power -MemberDefinition '[DllImport("kernel32.dll")] public static extern uint SetThreadExecutionState(uint esFlags);' -ErrorAction Stop
        [void][LiveTest.Power]::SetThreadExecutionState([uint32]'0x80000001')
        Write-Log 'Sleep mode is prevented while this test runs' 'Cyan'
    }
    catch {
        Write-Log "Could not prevent sleep mode: $($_.Exception.Message)" 'Yellow'
    }
}

$snapshotBefore = $null
$snapshotAfter = $null
$expectedChangedByTest = [System.Collections.Generic.HashSet[string]]::new()

try {
    if ($Mode -eq 'Full') {
        Write-Log 'Import snapshot BEFORE the tests' 'Cyan'
        $snapshotBefore = Get-ImportSnapshot -Label 'before'
        $Force = $true
    }

    #region Discover
    if ($Mode -eq 'Discover') {
        $run = Invoke-ConnectorScript -ScriptPath (Join-Path $sharedMailboxesPath 'permissions.ps1') -ActionContext (New-ListActionContext -Operation 'list') -ReadOnly
        Add-Result -Test 'Discover' -Step 'sharedMailboxes' -Target @{ Script = 'permissions.ps1' } -Run $run
        $sharedMailboxes = $run.Permissions | Where-Object { $_.identification.Permission -eq 'FullAccess' } |
            ForEach-Object { [pscustomobject]@{ Name = ($_.displayName -replace '^Shared Mailbox - ' -replace ' - Full Access$'); Id = $_.identification.Id } }

        $run = Invoke-ConnectorScript -ScriptPath (Join-Path $exchangeGroupsPath 'permissions.ps1') -ActionContext (New-ListActionContext -Operation 'list') -ReadOnly
        Add-Result -Test 'Discover' -Step 'exchangeGroups' -Target @{ Script = 'permissions.ps1' } -Run $run
        $groups = $run.Permissions | ForEach-Object { [pscustomobject]@{ Name = $_.displayName; Id = $_.identification.Id } }

        # User mailboxes: use the functions from importPermission.ps1 (without running its script part)
        $users = @()
        try {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $sharedMailboxesPath 'importPermission.ps1'), [ref]$null, [ref]$null)
            $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
                Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken', 'Get-ExOUserMailboxes' } |
                ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
            $ActionContext = New-ListActionContext -Operation 'list'
            $token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'
            $headers = @{
                Authorization     = "Bearer $token"
                'X-AnchorMailbox' = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$($configuration.TenantID)"
            }
            $users = Get-ExOUserMailboxes -Authorization $headers -TenantID $configuration.TenantID |
                ForEach-Object { [pscustomobject]@{ Name = $_.UserPrincipalName; Id = $_.ExternalDirectoryObjectId } }
            Remove-Variable token, headers
        }
        catch {
            Write-Log "Could not list user mailboxes: $($_.Exception.Message)" 'Yellow'
        }

        $discovered = [ordered]@{ Users = @($users); SharedMailboxes = @($sharedMailboxes); Groups = @($groups) }
        $discovered | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $runFolder 'discovered.json')
        Write-Log "Found $(@($users).Count) user mailboxes, $(@($sharedMailboxes).Count) shared mailboxes, $(@($groups).Count) groups" 'Cyan'
        Write-Log "Copy the test objects from $(Join-Path $runFolder 'discovered.json') to $TestInputPath" 'Cyan'
    }
    #endregion Discover

    #region Import
    if ($Mode -in 'Import', 'All') {
        foreach ($item in @(
                @{ Folder = $sharedMailboxesPath; Name = 'sharedMailboxes' },
                @{ Folder = $exchangeGroupsPath; Name = 'exchangeGroups' })) {
            foreach ($scriptName in 'permissions.ps1', 'importPermission.ps1') {
                $run = Invoke-ConnectorScript -ScriptPath (Join-Path $item.Folder $scriptName) -ActionContext (New-ListActionContext -Operation 'import') -ReadOnly
                Add-Result -Test 'Import' -Step "$($item.Name)/$scriptName" -Target @{ Script = $scriptName } -Run $run
                $items = if ($scriptName -eq 'permissions.ps1') { $run.Permissions } else { $run.Output }
                $sample = $items | Select-Object -First 3 | ConvertTo-Json -Depth 5 -Compress
                Write-Log "    $(@($items).Count) items, sample: $sample"
                $items | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $runFolder "$($item.Name)-$($scriptName -replace '\.ps1$').json")
            }
        }
    }
    #endregion Import

    #region Functional
    if ($Mode -in 'Functional', 'All') {
        $user = @($testInput.Users)[0]
        $mailbox = @($testInput.SharedMailboxes)[0]
        Confirm-Changes "Functional test: grant/revoke Full Access, Send As and Send on Behalf on [$($mailbox.Name)] for [$($user.Name)], and membership of $(@($testInput.Groups).Count) group(s)."

        foreach ($permission in 'FullAccess', 'SendAs', 'SendOnBehalf') {
            [void](Invoke-SharedMailboxAction -Test 'Functional' -Step 'grant' -Operation grant -Mailbox $mailbox -User $user -Permission $permission)
            [void](Invoke-SharedMailboxAction -Test 'Functional' -Step 'grant-again' -Operation grant -Mailbox $mailbox -User $user -Permission $permission)
            [void](Invoke-SharedMailboxAction -Test 'Functional' -Step 'revoke' -Operation revoke -Mailbox $mailbox -User $user -Permission $permission)
            [void](Invoke-SharedMailboxAction -Test 'Functional' -Step 'revoke-again' -Operation revoke -Mailbox $mailbox -User $user -Permission $permission)
        }

        foreach ($group in @($testInput.Groups)) {
            [void](Invoke-GroupAction -Test 'Functional' -Step 'grant' -Operation grant -Group $group -User $user)
            [void](Invoke-GroupAction -Test 'Functional' -Step 'grant-again' -Operation grant -Group $group -User $user)
            [void](Invoke-GroupAction -Test 'Functional' -Step 'revoke' -Operation revoke -Group $group -User $user)
            [void](Invoke-GroupAction -Test 'Functional' -Step 'revoke-again' -Operation revoke -Group $group -User $user)
        }
    }
    #endregion Functional

    #region Bulk
    if ($Mode -in 'Bulk', 'All', 'Full') {
        $permissions = @('FullAccess', 'SendAs') + $(if (-not $SkipSendOnBehalf) { 'SendOnBehalf' })
        if ($OnlyPermissions) { $permissions = @($OnlyPermissions) }
        $combinations = if ($Order -eq 'MailboxFirst') {
            foreach ($mailbox in @($testInput.SharedMailboxes)) {
                foreach ($user in @($testInput.Users)) {
                    foreach ($permission in $permissions) {
                        [pscustomobject]@{ Mailbox = $mailbox; User = $user; Permission = $permission; Key = "$($mailbox.Id)|$permission|$($user.Id)" }
                    }
                }
            }
        }
        else {
            foreach ($user in @($testInput.Users)) {
                foreach ($mailbox in @($testInput.SharedMailboxes)) {
                    foreach ($permission in $permissions) {
                        [pscustomobject]@{ Mailbox = $mailbox; User = $user; Permission = $permission; Key = "$($mailbox.Id)|$permission|$($user.Id)" }
                    }
                }
            }
        }
        $combinations = @($combinations)
        Confirm-Changes "Bulk test: $($combinations.Count) grants and $($combinations.Count) revokes per round, $BulkRounds round(s), on $(@($testInput.SharedMailboxes).Count) shared mailbox(es) for $(@($testInput.Users).Count) user(s) ($($permissions -join ', '), order $Order)."

        $initialState = Get-SharedMailboxPermissionState
        $preExisting = @($combinations | Where-Object { $initialState.Contains($_.Key) })
        # These permissions existed before and are removed by the revoke-all; expected difference in the Full comparison
        $preExisting | ForEach-Object { [void]$expectedChangedByTest.Add("sm|$($_.Key)") }
        if ($preExisting.Count -gt 0) {
            Write-Log "$($preExisting.Count) of the test permissions already exist before the test (grant will be idempotent)" 'Yellow'
        }

        for ($round = 1; $round -le $BulkRounds; $round++) {
            foreach ($operation in 'grant', 'revoke') {
                Write-Log "Bulk round $($round): $($operation) $($combinations.Count) permissions" 'Cyan'
                foreach ($combination in $combinations) {
                    [void](Invoke-SharedMailboxAction -Test "Bulk-R$round" -Step $operation -Operation $operation -Mailbox $combination.Mailbox -User $combination.User -Permission $combination.Permission)
                }

                Write-Log "Waiting $StateCheckDelaySeconds seconds before the independent state check" 'Cyan'
                Start-Sleep -Seconds $StateCheckDelaySeconds
                $state = Get-SharedMailboxPermissionState
                $presentCount = @($combinations | Where-Object { $state.Contains($_.Key) }).Count
                Write-Log "Independent state check after $($operation): $($presentCount) of $($combinations.Count) test permissions present (expected $(if ($operation -eq 'grant') { $combinations.Count } else { 0 }))" 'Cyan'
                foreach ($combination in $combinations) {
                    $present = $state.Contains($combination.Key)
                    $lastResult = $results | Where-Object { $_.Test -eq "Bulk-R$round" -and $_.Step -eq $operation -and $_.Target.Mailbox -eq $combination.Mailbox.Name -and $_.Target.User -eq $combination.User.Name -and $_.Target.Permission -eq $combination.Permission } | Select-Object -Last 1
                    $expectedPresent = $operation -eq 'grant'
                    if ($present -ne $expectedPresent) {
                        $mismatch = [pscustomobject]@{
                            Round = $round; Operation = $operation; Mailbox = $combination.Mailbox.Name; User = $combination.User.Name
                            Permission = $combination.Permission; ScriptReportedSuccess = $lastResult.Success; PresentAfterWait = $present
                        }
                        $stateMismatches.Add($mismatch)
                        Write-Log "    STATE MISMATCH: $($mismatch | ConvertTo-Json -Compress)" $(if ($lastResult.Success) { 'Red' } else { 'Yellow' })
                    }
                }
            }
        }
    }
    #endregion Bulk

    #region BulkGroups
    if ($Mode -in 'BulkGroups', 'Full') {
        if (@($testInput.Groups).Count -eq 0) { throw "testinput.json: 'Groups' is empty" }
        $groupCombinations = @(foreach ($group in @($testInput.Groups)) {
                foreach ($user in @($testInput.Users)) {
                    [pscustomobject]@{ Group = $group; User = $user; Key = "$($group.Id)|$($user.Id)" }
                }
            })
        Confirm-Changes "Group bulk test: $($groupCombinations.Count) adds and $($groupCombinations.Count) removes per round, $BulkRounds round(s), on $(@($testInput.Groups).Count) group(s) for $(@($testInput.Users).Count) user(s)."

        $initialGroupState = Get-GroupMembershipState
        $preExistingMembers = @($groupCombinations | Where-Object { $initialGroupState.Contains($_.Key) })
        if ($preExistingMembers.Count -gt 0) {
            Write-Log "$($preExistingMembers.Count) of the test memberships already exist before the test (add will be idempotent)" 'Yellow'
        }
        $preExistingMembers | ForEach-Object { [void]$expectedChangedByTest.Add("grp|$($_.Key)") }

        for ($round = 1; $round -le $BulkRounds; $round++) {
            foreach ($operation in 'grant', 'revoke') {
                Write-Log "Group bulk round $($round): $($operation) $($groupCombinations.Count) memberships" 'Cyan'
                foreach ($combination in $groupCombinations) {
                    [void](Invoke-GroupAction -Test "BulkGroups-R$round" -Step $operation -Operation $operation -Group $combination.Group -User $combination.User)
                }

                Write-Log "Waiting $StateCheckDelaySeconds seconds before the independent state check" 'Cyan'
                Start-Sleep -Seconds $StateCheckDelaySeconds
                $state = Get-GroupMembershipState
                $presentCount = @($groupCombinations | Where-Object { $state.Contains($_.Key) }).Count
                Write-Log "Independent group state check after $($operation): $($presentCount) of $($groupCombinations.Count) test memberships present (expected $(if ($operation -eq 'grant') { $groupCombinations.Count } else { 0 }))" 'Cyan'
                foreach ($combination in $groupCombinations) {
                    $present = $state.Contains($combination.Key)
                    $expectedPresent = $operation -eq 'grant'
                    if ($present -ne $expectedPresent) {
                        $lastResult = $results | Where-Object { $_.Test -eq "BulkGroups-R$round" -and $_.Step -eq $operation -and $_.Target.Group -eq $combination.Group.Name -and $_.Target.User -eq $combination.User.Name } | Select-Object -Last 1
                        $mismatch = [pscustomobject]@{
                            Round = $round; Operation = $operation; Group = $combination.Group.Name; User = $combination.User.Name
                            Permission = 'Member'; ScriptReportedSuccess = $lastResult.Success; PresentAfterWait = $present
                        }
                        $stateMismatches.Add($mismatch)
                        Write-Log "    STATE MISMATCH: $($mismatch | ConvertTo-Json -Compress)" $(if ($lastResult.Success) { 'Red' } else { 'Yellow' })
                    }
                }
            }
        }
    }
    #endregion BulkGroups

    if ($Mode -eq 'Full') {
        Write-Log 'Import snapshot AFTER the tests' 'Cyan'
        $snapshotAfter = Get-ImportSnapshot -Label 'after'
    }
}
finally {
    #region Summary
    $summary = [ordered]@{
        Mode           = $Mode
        Tenant         = $configuration.TenantID
        Repo           = "$branch@$commit"
        Actions        = $results.Count
        Groups         = @($results | Group-Object Test, Step | ForEach-Object {
                $durations = @($_.Group.DurationSec)
                [ordered]@{
                    TestStep       = $_.Name
                    Count          = $_.Count
                    Success        = @($_.Group | Where-Object Success).Count
                    Failed         = @($_.Group | Where-Object { -not $_.Success }).Count
                    Over30Sec      = @($_.Group | Where-Object Over30Sec).Count
                    Retries        = ($_.Group | Measure-Object Retries -Sum).Sum
                    AvgDurationSec = [math]::Round(($durations | Measure-Object -Average).Average, 1)
                    MaxDurationSec = ($durations | Measure-Object -Maximum).Maximum
                    ChecksMax      = ($_.Group | Where-Object { $null -ne $_.Checks } | Measure-Object Checks -Maximum).Maximum
                }
            })
        # Script reported success, but the independent check after the wait shows a different state
        FalseSuccess   = @($stateMismatches | Where-Object ScriptReportedSuccess).Count
        StateMismatches = @($stateMismatches)
    }
    if ($null -ne $snapshotBefore -and $null -ne $snapshotAfter) {
        # After the run the tenant should be back in its original state, except for pre-existing test permissions
        $missingAfter = @($snapshotBefore | Where-Object { -not $snapshotAfter.Contains($_) -and -not $expectedChangedByTest.Contains($_) })
        $extraAfter = @($snapshotAfter | Where-Object { -not $snapshotBefore.Contains($_) })
        $removedAsExpected = @($snapshotBefore | Where-Object { -not $snapshotAfter.Contains($_) -and $expectedChangedByTest.Contains($_) })
        $summary.BeforeAfter = [ordered]@{
            AssignmentsBefore   = $snapshotBefore.Count
            AssignmentsAfter    = $snapshotAfter.Count
            UnexpectedMissing   = $missingAfter
            UnexpectedExtra     = $extraAfter
            RemovedPreExisting  = $removedAsExpected
        }
    }
    if ($CrossServerConfirm) {
        $confirmRecords = @($results | Where-Object { $_.Target.Permission -eq 'SendAs' -and $_.Test -like 'Bulk-*' })
        $confirmTimes = @($confirmRecords | Where-Object { $null -ne $_.ConfirmMs } | ForEach-Object ConfirmMs | Sort-Object)
        $summary.CrossServerConfirm = [ordered]@{
            SendAsActions = $confirmRecords.Count
            Confirmed     = $confirmTimes.Count
            NotConfirmed  = @($confirmRecords | Where-Object { $_.AuditLogs -match 'cross-server confirm' }).Count
            MedianMs      = $(if ($confirmTimes.Count) { $confirmTimes[[math]::Floor($confirmTimes.Count / 2)] })
            P95Ms         = $(if ($confirmTimes.Count) { $confirmTimes[[math]::Min($confirmTimes.Count - 1, [math]::Floor(0.95 * $confirmTimes.Count))] })
            MaxMs         = $(if ($confirmTimes.Count) { $confirmTimes[-1] })
            Over30Sec     = @($confirmRecords | Where-Object Over30Sec).Count
        }
    }
    $summary | ConvertTo-Json -Depth 6 | Set-Content -LiteralPath (Join-Path $runFolder 'summary.json')
    Write-Log ''
    Write-Log 'Summary' 'Cyan'
    Write-Log ("{0,-40} {1,5} {2,5} {3,6} {4,7} {5,7} {6,7} {7,7}" -f 'Test, Step', 'Count', 'OK', 'Failed', '>30s', 'Retries', 'AvgSec', 'MaxSec')
    foreach ($group in $summary.Groups) {
        Write-Log ("{0,-40} {1,5} {2,5} {3,6} {4,7} {5,7} {6,7} {7,7}" -f $group.TestStep, $group.Count, $group.Success, $group.Failed, $group.Over30Sec, $group.Retries, $group.AvgDurationSec, $group.MaxDurationSec)
    }
    Write-Log "False success (script OK, state wrong after wait): $($summary.FalseSuccess) | State mismatches: $($stateMismatches.Count)" $(if ($summary.FalseSuccess) { 'Red' } else { 'Green' })
    if ($summary.CrossServerConfirm) {
        $c = $summary.CrossServerConfirm
        Write-Log "Cross-server confirm: $($c.Confirmed) of $($c.SendAsActions) confirmed, not confirmed $($c.NotConfirmed), median $($c.MedianMs) ms, p95 $($c.P95Ms) ms, max $($c.MaxMs) ms, actions over 30 s: $($c.Over30Sec)" 'Cyan'
    }
    if ($summary.BeforeAfter) {
        $ba = $summary.BeforeAfter
        Write-Log "Before/after: $($ba.AssignmentsBefore) assignments before, $($ba.AssignmentsAfter) after | unexpected missing: $($ba.UnexpectedMissing.Count) | unexpected extra: $($ba.UnexpectedExtra.Count) | pre-existing test permissions removed: $($ba.RemovedPreExisting.Count)" $(if ($ba.UnexpectedMissing.Count + $ba.UnexpectedExtra.Count) { 'Red' } else { 'Green' })
        $ba.UnexpectedMissing + $ba.UnexpectedExtra | ForEach-Object { Write-Log "    $_" 'Red' }
    }
    Write-Log "Results: $runFolder" 'Cyan'
    #endregion Summary
}
