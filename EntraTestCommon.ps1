<#
.SYNOPSIS
    Shared setup of the Entra live tests (Test-EntraLiveFull.ps1, Test-EntraLifecycle.ps1). Dot-source it:
        . (Join-Path $PSScriptRoot 'EntraTestCommon.ps1') -RunName 'EntraLiveFull' -LogName 'entra-full.log'
    Provides: logging and verdicts (PASS / FAIL / SKIP / NOPERM), Graph helpers, an Exchange Online connection with
    Connect-ManagedExchangeOnline (as HelloID provides it), Set-Mailbox / New-Mailbox / Invoke-RestMethod proxies that
    record the calls of the connector scripts, and Invoke-ConnectorScript to run one connector script like HelloID does.
    Without -AllowLifecycle creating or deleting accounts and invitations is blocked. With -AllowLifecycle accounts may
    be created, and only accounts created in this run may be deleted.
#>
param(
    [Parameter(Mandatory)][string]$RunName,
    [Parameter(Mandatory)][string]$LogName,
    [switch]$AllowLifecycle
)
$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_$RunName"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$script:logPath = Join-Path $runFolder $LogName
# Full console output of the run, for analysis afterwards
try { Start-Transcript -LiteralPath (Join-Path $runFolder 'console.log') -Force | Out-Null } catch { }
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $script:logPath -Value $line
}
$script:verdicts = [System.Collections.Generic.List[object]]::new()
# A failed check caused by a missing API permission of the app registration is NOPERM instead of FAIL (pass the script result as -R)
$script:noPermPattern = '403|Forbidden|Authorization_RequestDenied|Insufficient privileges|Access is denied|AccessDenied'
function Write-Check([string]$Name, [bool]$Pass, [string]$Detail, $R = $null) {
    $result = if ($Pass) { 'PASS' } elseif ($R -and ("$($R.Audit) $($R.Errors -join ' ')" -match $script:noPermPattern)) { 'NOPERM' } else { 'FAIL' }
    $script:verdicts.Add([pscustomobject]@{ Check = $Name; Result = $result; Detail = $Detail })
    Write-Log ("{0} {1} | {2}" -f $result, $Name, $Detail) $(switch ($result) { 'PASS' { 'Green' } 'NOPERM' { 'Magenta' } default { 'Red' } })
}
function Write-Summary {
    $failed = @($script:verdicts | Where-Object Result -eq 'FAIL')
    $noPerm = @($script:verdicts | Where-Object Result -eq 'NOPERM')
    $skipped = @($script:verdicts | Where-Object Result -eq 'SKIP')
    $counted = @($script:verdicts | Where-Object Result -in 'PASS', 'FAIL')
    $script:verdicts | Export-Csv -LiteralPath (Join-Path $runFolder 'checks.csv') -NoTypeInformation
    if ($noPerm) { Write-Log "Missing API permissions of the app registration (NOPERM): $(($noPerm.Check) -join '; ')" 'Magenta' }
    Write-Log ("Result: {0} of {1} checks passed{2}{3}{4}" -f ($counted.Count - $failed.Count), $counted.Count, $(if ($noPerm) { ", $($noPerm.Count) missing permission" }), $(if ($skipped) { ", $($skipped.Count) skipped" }), $(if ($failed) { " - FAIL: $(($failed.Check) -join '; ')" })) $(if ($failed) { 'Red' } else { 'Green' })
    Write-Log "Log: $script:logPath"
    try { Stop-Transcript | Out-Null } catch { }
}
function Write-Skip([string]$Name, [string]$Reason) {
    $script:verdicts.Add([pscustomobject]@{ Check = $Name; Result = 'SKIP'; Detail = $Reason })
    Write-Log "SKIP $Name | $Reason" 'Yellow'
}
function Get-FirstLine([string]$Text) { (("$Text") -split "`r?`n")[0] }

#region setup: configuration, tokens, Exchange Online
$text = (Get-Content -LiteralPath $ActionContextPath -Raw).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$script:baseConfigJson = ($text | ConvertFrom-Json).Configuration | ConvertTo-Json -Depth 5
$configuration = $script:baseConfigJson | ConvertFrom-Json
$ActionContext = [pscustomobject]@{ Configuration = $configuration }
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $RepoPath 'create.ps1'), [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
$script:certificate = Get-MSEntraCertificate
$script:graphToken = Get-MSEntraAccessToken -Certificate $script:certificate
$script:tokenTime = Get-Date
function Get-GraphHeaders {
    if (((Get-Date) - $script:tokenTime).TotalMinutes -gt 40) { $script:graphToken = Get-MSEntraAccessToken -Certificate $script:certificate; $script:tokenTime = Get-Date }
    @{ Authorization = "Bearer $script:graphToken"; ConsistencyLevel = 'eventual'; 'Content-Type' = 'application/json' }
}
# Graph call of the test itself (not counted as a call of a connector script). -Plain: without ConsistencyLevel, as most
# connector lookups do (a new value can be found earlier with ConsistencyLevel eventual than without)
function Invoke-Graph([string]$Uri, [string]$Method = 'GET', $Body, [switch]$Plain) {
    $headers = Get-GraphHeaders
    if ($Plain) { $headers.Remove('ConsistencyLevel') }
    $p = @{ Uri = $(if ($Uri -like 'https://*') { $Uri } else { "https://graph.microsoft.com/v1.0$Uri" }); Method = $Method; Headers = $headers }
    if ($null -ne $Body) { $p.Body = ($Body | ConvertTo-Json -Depth 10); $p.ContentType = 'application/json; charset=utf-8' }
    Microsoft.PowerShell.Utility\Invoke-RestMethod @p -ErrorAction Stop
}
function Get-GraphAll([string]$Uri) {
    $all = [System.Collections.Generic.List[object]]::new()
    do { $page = Invoke-Graph $Uri; @($page.value) | ForEach-Object { $all.Add($_) }; $Uri = $page.'@odata.nextLink' } while ($Uri)
    $all
}
function Get-StatusCode($ErrorRecord) { try { [int]$ErrorRecord.Exception.Response.StatusCode } catch { 0 } }
# Polls until the condition is true (replication of Graph and Exchange Online), returns the last value of the condition
function Wait-Until([scriptblock]$Condition, [int]$Seconds = 90, [int]$Interval = 5) {
    $deadline = (Get-Date).AddSeconds($Seconds)
    do {
        $ok = try { & $Condition } catch { $false }
        if ($ok) { return $true }
        Start-Sleep -Seconds $Interval
    } while ((Get-Date) -lt $deadline)
    return $false
}

# Waits until a plain lookup (as the connector scripts do) finds something 3 times in a row: replicas can differ
function Wait-Findable([string]$Uri, [int]$Seconds = 180) {
    $deadline = (Get-Date).AddSeconds($Seconds); $hits = 0
    do {
        $found = try { @((Invoke-Graph $Uri -Plain).value).Count -ge 1 } catch { $false }
        if ($found) { $hits++ } else { $hits = 0 }
        if ($hits -ge 3) { return $true }
        Start-Sleep -Seconds 5
    } while ((Get-Date) -lt $deadline)
    return $false
}

# HelloID provides Connect-ManagedExchangeOnline; here it is the ExchangeOnlineManagement module, connected once
if ($PSVersionTable.PSEdition -eq 'Desktop' -and -not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    # Windows PowerShell 5.1 has its own module folder and needs TLS 1.2 and the NuGet provider for the PowerShell Gallery
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12
    if (-not (Get-PackageProvider -Name NuGet -ListAvailable -ErrorAction SilentlyContinue)) { Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force | Out-Null }
}
if (-not (Get-Module -ListAvailable -Name ExchangeOnlineManagement)) {
    Write-Log 'Installing module ExchangeOnlineManagement (CurrentUser)' 'Yellow'
    Install-Module ExchangeOnlineManagement -Scope CurrentUser -Force -AllowClobber
}
Import-Module ExchangeOnlineManagement -Verbose:$false
Connect-ExchangeOnline -Organization $configuration.Organization -AppId $configuration.AppId -Certificate $script:certificate -ShowBanner:$false -Verbose:$false
# State shared with the proxies below. Global, because a connector script runs in its own pipeline (see Invoke-ConnectorScript).
# Module-qualified names of the real Set-Mailbox and New-Mailbox (the global proxies below have the same names).
$global:EntraTest = @{
    ExoCalls        = [System.Collections.Generic.List[string]]::new()
    GraphWrites     = [System.Collections.Generic.List[string]]::new()
    CreatedUserIds  = [System.Collections.Generic.List[string]]::new()
    CreatedGroupIds = [System.Collections.Generic.List[string]]::new()
    AllowLifecycle  = [bool]$AllowLifecycle
    OrigSetMailbox  = "$((Get-Command Set-Mailbox -CommandType Function | Select-Object -First 1).ModuleName)\Set-Mailbox"
    OrigNewMailbox  = "$((Get-Command New-Mailbox -CommandType Function | Select-Object -First 1).ModuleName)\New-Mailbox"
}
$script:origSetMailbox = $global:EntraTest.OrigSetMailbox
$script:exoCalls = $global:EntraTest.ExoCalls
$script:graphWrites = $global:EntraTest.GraphWrites
$script:createdUserIds = $global:EntraTest.CreatedUserIds
$script:createdGroupIds = $global:EntraTest.CreatedGroupIds
function global:Connect-ManagedExchangeOnline { [CmdletBinding()] param($Organization, $AppID, $Certificate) }
# Records every Set-Mailbox of a connector script (with or without -WhatIf) and passes it on to the module
function global:Set-Mailbox {
    [CmdletBinding(SupportsShouldProcess)]
    param($Identity, $HiddenFromAddressListsEnabled, $CustomAttribute10, $EmailAddresses)
    $params = @{}
    foreach ($key in $PSBoundParameters.Keys) { if ($key -notin 'Verbose', 'WhatIf', 'Confirm') { $params[$key] = $PSBoundParameters[$key] } }
    $whatIf = [bool]$PSBoundParameters['WhatIf']
    $global:EntraTest.ExoCalls.Add("Set-Mailbox $(($params.Keys | Where-Object { $_ -notin 'ErrorAction', 'WarningAction' } | Sort-Object) -join ',')$(if ($whatIf) { ' -WhatIf' })")
    if ($whatIf) { & $global:EntraTest.OrigSetMailbox @params -WhatIf } else { & $global:EntraTest.OrigSetMailbox @params }
}
function global:New-Mailbox {
    [CmdletBinding()]
    param($Alias, $Name, $DisplayName, $PrimarySmtpAddress, $MicrosoftOnlineServicesID, $ResetPasswordOnNextLogon, $Password, $FirstName)
    if (-not $global:EntraTest.AllowLifecycle) { throw 'Blocked by the test: New-Mailbox (no accounts are created)' }
    $params = @{}
    foreach ($key in $PSBoundParameters.Keys) { if ($key -ne 'Verbose') { $params[$key] = $PSBoundParameters[$key] } }
    $global:EntraTest.ExoCalls.Add("New-Mailbox $MicrosoftOnlineServicesID")
    $mailbox = & $global:EntraTest.OrigNewMailbox @params
    if ($mailbox.ExternalDirectoryObjectId) { $global:EntraTest.CreatedUserIds.Add("$($mailbox.ExternalDirectoryObjectId)") }
    $mailbox
}
function Set-MailboxDirect { param([hashtable]$Params) & $script:origSetMailbox @Params -ErrorAction Stop -WarningAction SilentlyContinue }
function Get-Mbx([string]$Id) { Get-EXOMailbox -Identity $Id -Properties HiddenFromAddressListsEnabled, CustomAttribute10, EmailAddresses, ExternalDirectoryObjectId -ErrorAction Stop }

# Records every Graph call of a connector script; blocks creating or deleting accounts and invitations
function global:Invoke-RestMethod {
    [CmdletBinding()]
    param($Uri, $Method = 'GET', $Headers, $Body, $ContentType, $TimeoutSec)
    $isWrite = "$Method" -ne 'GET' -and "$Uri" -notlike '*login.microsoftonline.com*' -and "$Uri" -notlike '*/$batch'
    if ($isWrite) {
        $global:EntraTest.GraphWrites.Add("$Method $Uri")
        $isCreate = "$Method" -eq 'POST' -and ("$Uri" -match '/v1\.0/users(\?|$)' -or "$Uri" -like '*/invitations*')
        $isDelete = "$Method" -eq 'DELETE' -and "$Uri" -match '/v1\.0/users/([^/?]+)$'
        if (($isCreate -and -not $global:EntraTest.AllowLifecycle) -or ($isDelete -and $Matches[1] -notin $global:EntraTest.CreatedUserIds)) {
            throw "Blocked by the test: $Method $Uri"
        }
    }
    $params = @{ Uri = $Uri; Method = $Method }
    foreach ($name in 'Headers', 'Body', 'ContentType', 'TimeoutSec') { if ($PSBoundParameters.ContainsKey($name)) { $params[$name] = $PSBoundParameters[$name] } }
    $response = Microsoft.PowerShell.Utility\Invoke-RestMethod @params -ErrorAction Stop
    # Remember what a connector script created, so the test can always clean it up
    if ("$Method" -eq 'POST' -and "$Uri" -match '/v1\.0/users(\?|$)' -and $response.id) { $global:EntraTest.CreatedUserIds.Add("$($response.id)") }
    if ("$Method" -eq 'POST' -and "$Uri" -like '*/invitations*' -and $response.invitedUser.id) { $global:EntraTest.CreatedUserIds.Add("$($response.invitedUser.id)") }
    if ("$Method" -eq 'POST' -and "$Uri" -match '/v1\.0/groups$' -and $response.id) { $global:EntraTest.CreatedGroupIds.Add("$($response.id)") }
    $response
}

function ConvertTo-Copy($Object) { if ($null -eq $Object) { return $null } ; ($Object | ConvertTo-Json -Depth 10) | ConvertFrom-Json }

# Runs one connector script like HelloID does. $Patch replaces a line at the top of the script (e.g. a setting) in a copy.
function Invoke-ConnectorScript {
    param([string]$Path, [hashtable]$Context = @{}, [object]$Person = $null, [hashtable]$Config = @{}, [hashtable]$Patch = $null)
    $scriptPath = Join-Path $RepoPath $Path
    if ($Patch) {
        $content = Get-Content -LiteralPath $scriptPath -Raw
        foreach ($key in $Patch.Keys) {
            if (-not $content.Contains($key)) { throw "Patch text [$key] not found in $Path" }
            $content = $content.Replace($key, $Patch[$key])
        }
        $scriptPath = Join-Path $runFolder ("patched_" + ($Path -replace '[\\/]', '_'))
        Set-Content -LiteralPath $scriptPath -Value $content -Encoding UTF8
    }
    $cfg = $script:baseConfigJson | ConvertFrom-Json
    foreach ($key in $Config.Keys) { $cfg | Add-Member -NotePropertyName $key -NotePropertyValue $Config[$key] -Force }
    $data = if ($Context.ContainsKey('Data')) { [pscustomobject]$Context.Data } else { [pscustomobject]@{} }
    $actionContext = [pscustomobject]@{
        Configuration            = $cfg
        DryRun                   = [bool]$Context.DryRun
        Origin                   = $(if ($Context.Origin) { $Context.Origin } else { 'enforcement' })
        Operation                = $(if ($Context.Operation) { $Context.Operation } else { 'create' })
        PermissionDisplayName    = $(if ($Context.PermissionDisplayName) { $Context.PermissionDisplayName } else { 'Entra live test' })
        References               = [pscustomobject]@{ Account = $Context.Account; ManagerAccount = $Context.ManagerAccount; Permission = $(if ($Context.Permission) { [pscustomobject]$Context.Permission }) }
        Data                     = ConvertTo-Copy $data
        # As HelloID: the fields of the field mapping that are used for the import
        ImportFields             = $(if ($Context.ImportFields) { $Context.ImportFields } else { @('id', 'displayName', 'userPrincipalName', 'accountEnabled', 'employeeId', 'mail', 'givenName', 'surname') })
        CurrentPermissions       = @($Context.CurrentPermissions | Where-Object { $_ } | ForEach-Object { [pscustomobject]$_ })
        CorrelationConfiguration = [pscustomobject]@{ Enabled = $true; AccountField = $(if ($Context.CorrelationField) { $Context.CorrelationField } else { 'employeeId' }); PersonField = 'Person.ExternalId'; PersonFieldValue = $Context.CorrelationValue }
    }
    $outputContext = [pscustomobject]@{
        Data = ConvertTo-Copy $data; PreviousData = [pscustomobject]@{}
        AuditLogs = [System.Collections.Generic.List[object]]::new(); AccountReference = $null; Success = $false; AccountCorrelated = $false
        Permissions = [System.Collections.Generic.List[object]]::new(); SubPermissions = [System.Collections.Generic.List[object]]::new()
        NonUniqueFields = [System.Collections.Generic.List[string]]::new()
    }
    $personContext = if ($Person) { $Person } else { [pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = 'entra-live-test' }; Manager = [pscustomobject]@{} } }
    $writesBefore = $script:graphWrites.Count; $exoBefore = $script:exoCalls.Count
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    # In HelloID every script runs on its own. Here it runs in a separate pipeline of this runspace (same Exchange Online
    # connection and proxies), so $PSCmdlet, break, continue or exit inside the script (or a module it calls) cannot stop the test.
    $resourceContext = if ($Context.Resources) { [pscustomobject]@{ SourceData = @($Context.Resources | ForEach-Object { [pscustomobject]$_ }) } }
    $runner = @'
param($actionContext, $outputContext, $personContext, $resourceContext, $__path)
$InformationPreference = 'Continue'; $WarningPreference = 'Continue'; $ErrorActionPreference = 'Continue'
# The connector script must not reach a $PSCmdlet of the caller (Set-MailboxWithRetry calls $PSCmdlet.ThrowTerminatingError)
$PSCmdlet = $null
# The script text is read as UTF-8, as HelloID passes it (Windows PowerShell 5.1 would read a file without BOM as ANSI)
$__text = [System.IO.File]::ReadAllText($__path, [System.Text.Encoding]::UTF8)
# The marker is part of the script text, as HelloID runs the script inside its own wrapper: a return or exit at script
# level skips the marker (in HelloID it ends the run before $outputContext is read, so the action fails)
& { . ([scriptblock]::Create($__text + "`r`n'__SCRIPT_END__'")) } *>&1
'@
    $ps = [powershell]::Create('CurrentRunspace')
    try {
        $null = $ps.AddScript($runner, $true).AddArgument($actionContext).AddArgument($outputContext).AddArgument($personContext).AddArgument($resourceContext).AddArgument($scriptPath)
        $stream = @($ps.Invoke())
        $stream += @($ps.Streams.Error)
    }
    catch { $stream = @([System.Management.Automation.ErrorRecord]::new($_.Exception.GetBaseException(), 'ScriptTerminated', 'NotSpecified', $null)) }
    finally { $ps.Dispose() }
    $ended = @($stream | Where-Object { $_ -is [string] -and $_ -eq '__SCRIPT_END__' }).Count -gt 0
    $stream = @($stream | Where-Object { -not ($_ -is [string] -and $_ -eq '__SCRIPT_END__') })
    if (-not $ended) { $stream += [System.Management.Automation.ErrorRecord]::new([System.Exception]::new('The script did not run to the end (terminating error, return or exit at script level, or break/continue outside a loop). HelloID does not read the outputContext then'), 'ScriptEndedEarly', 'NotSpecified', $null) }
    $stopwatch.Stop()
    $result = [pscustomobject]@{
        Seconds          = [math]::Round($stopwatch.Elapsed.TotalSeconds, 1)
        EndedEarly       = -not $ended
        Success          = [bool]$outputContext.Success -and $ended
        Audit            = (@($outputContext.AuditLogs | ForEach-Object { "$(if ($_.IsError) { 'ERROR: ' })$($_.Message)" }) -join ' | ')
        Errors           = @($stream | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { "$_" })
        Warnings         = @($stream | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
        Info             = @($stream | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { "$($_.MessageData)" })
        Output           = @($stream | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] -and $_ -isnot [System.Management.Automation.WarningRecord] -and $_ -isnot [System.Management.Automation.ErrorRecord] -and $null -ne $_ })
        Permissions      = @($outputContext.Permissions)
        SubPermissions   = @($outputContext.SubPermissions)
        OutputData       = $outputContext.Data
        NonUniqueFields  = @($outputContext.NonUniqueFields)
        AccountReference = $outputContext.AccountReference
        Correlated       = [bool]$outputContext.AccountCorrelated
        GraphWrites      = @($script:graphWrites | Select-Object -Skip $writesBefore)
        ExoCalls         = @($script:exoCalls | Select-Object -Skip $exoBefore)
    }
    $result | Add-Member -NotePropertyName Actions -NotePropertyValue "$(($result.Info | Where-Object { $_ -like 'Actions to be executed*' } | Select-Object -First 1) -replace '^Actions to be executed: ', '')"
    $result
}
function Write-Detail($Result) {
    foreach ($m in @($Result.Errors) + @($Result.Warnings | Where-Object { $_ -notmatch '^Retry' })) { Write-Log "      ! $(Get-FirstLine $m)" 'DarkYellow' }
}
function Write-SectionError([string]$Section, $ErrorRecord) {
    Write-Check "section $Section ran to the end" $false "stopped: $(Get-FirstLine $ErrorRecord.Exception.Message) (line $($ErrorRecord.InvocationInfo.ScriptLineNumber))" ([pscustomobject]@{ Audit = "$($ErrorRecord.Exception.Message)"; Errors = @() })
}
function Test-NoRawJson([string]$Text) { $Text -notmatch '\{\s*"error"' -and $Text -notmatch '"code"\s*:' }
#endregion
