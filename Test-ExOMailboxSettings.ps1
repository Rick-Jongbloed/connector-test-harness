<#
.SYNOPSIS
    Live test of folderPermission, outOfOffice and regionalConfiguration (test tenant only). Uses the first user from
    testinput.json (or -UserIndex) and writes a PASS/FAIL line per check to results\<timestamp>_MailboxSettings\settings.log.

      0. Saves the original calendar permission (Default), auto reply and regional configuration of the test user to
         original-state.json. The finally block always puts them back and checks the restore.
      1. Beta Admin API: Get-MailboxFolderStatistics, Get-MailboxFolderPermission, Get-MailboxAutoReplyConfiguration and
         Get-MailboxRegionalConfiguration with the Entra object id as identity and an Oid anchor.
      2. folderPermission: permissions.ps1 (4 entries), grant of every access right with an independent check, grant
         again (idempotent), DryRun (no change).
      3. outOfOffice: revoke without OutOfOfficeReply (must fail), revoke (Enabled, message with line breaks), grant
         (Disabled, messages cleared), grant again.
      4. regionalConfiguration: permissions.ps1, grant with an independent check of language, date/time format and time
         zone, grant again, unknown permission id (must fail).
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = '',
    [string]$TestInputPath = '',
    [int]$UserIndex = 0,
    # Language used for the restore when the mailbox had no regional configuration (it cannot be cleared)
    [string]$UnsetFallbackLanguage = 'en-US',
    # Date and time format that are valid for -UnsetFallbackLanguage (Exchange rejects a language change when the current formats do not fit the new language)
    [string]$UnsetFallbackDateFormat = 'M/d/yyyy',
    [string]$UnsetFallbackTimeFormat = 'h:mm tt',
    # Only restore a previous run's test user: set the regional configuration to -UnsetFallbackLanguage and stop
    [switch]$ResetRegionalOnly
)

# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }

# Windows PowerShell 5.1 does not always use TLS 1.2 by default
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_MailboxSettings"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'settings.log'
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $line
}
$script:verdicts = [System.Collections.Generic.List[object]]::new()
function Write-Check([string]$Name, [bool]$Pass, [string]$Detail) {
    $script:verdicts.Add([pscustomobject]@{ Check = $Name; Pass = $Pass; Detail = $Detail })
    Write-Log ("{0} {1} | {2}" -f $(if ($Pass) { 'PASS' } else { 'FAIL' }), $Name, $Detail) $(if ($Pass) { 'Green' } else { 'Red' })
}
function Get-FirstLine([object]$ErrorRecord) {
    ((("$($ErrorRecord.Exception.Message) $($ErrorRecord.ErrorDetails.Message)") -split "`r?`n") | Where-Object { $_.Trim() } | Select-Object -First 1)
}

trap {
    Write-Log "FATAL: $(($_.Exception.Message -split "`r?`n")[0]) $(($_.ErrorDetails.Message -replace '\s+', ' '))" 'Red'
    break
}

#region setup
$text = (Get-Content -LiteralPath $ActionContextPath -Raw).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$configuration = ($text | ConvertFrom-Json).Configuration
$ActionContext = [pscustomobject]@{ Configuration = $configuration }
$connectorScript = Join-Path $RepoPath 'permissions\folderPermission\grantPermission.ps1'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($connectorScript, [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
$script:token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'
$tenant = $configuration.TenantID
$testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
$user = @($testInput.Users)[$UserIndex]
if (-not $user.Id) { throw "testinput.json: no user at index $UserIndex" }
$userId = "$($user.Id)".Trim()
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Repo $branch@$commit | tenant $tenant | test user $($user.Name) ($userId)" 'Cyan'

function Invoke-ExO {
    # One beta InvokeCommand on the test user's mailbox, ErrorAction Stop, throws on @adminapi.errors
    param([string]$CmdletName, [hashtable]$Parameters = @{})
    $parameters = @{ ErrorAction = 'Stop' } + $Parameters
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $parameters } } | ConvertTo-Json -Depth 10 -Compress
    $headers = @{
        Authorization     = "Bearer $script:token"
        Accept            = 'application/json'
        'X-AnchorMailbox' = "Oid:$userId@$tenant"
        'client-request-id' = [guid]::NewGuid().ToString()
    }
    $response = Invoke-RestMethod -Uri "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand" -Method Post -Headers $headers `
        -ContentType 'application/json; charset=utf-8' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 120
    if ($response.'@adminapi.errors') { throw "$($CmdletName): $($response.'@adminapi.errors' | ConvertTo-Json -Depth 5 -Compress)" }
    @($response.value | Where-Object { $null -ne $_ })
}

function Get-CalendarFolder {
    Invoke-ExO 'Get-MailboxFolderStatistics' @{ Identity = $userId; FolderScope = 'Calendar' } |
        Where-Object { $_.FolderType -eq 'Calendar' } | Select-Object -First 1
}
function Get-DefaultCalendarRights([string]$FolderName) {
    $entry = Invoke-ExO 'Get-MailboxFolderPermission' @{ Identity = "$($userId):\$FolderName"; User = 'Default' } | Select-Object -First 1
    @($entry.AccessRights) -join ','
}
function Get-AutoReply { Invoke-ExO 'Get-MailboxAutoReplyConfiguration' @{ Identity = $userId } | Select-Object -First 1 }
function Get-Regional { Invoke-ExO 'Get-MailboxRegionalConfiguration' @{ Identity = $userId } | Select-Object -First 1 }

function Invoke-ConnectorScript {
    # Runs a connector script in its own scope with $actionContext / $outputContext, like HelloID does
    param([string]$Folder, [string]$File, [object]$Permission, [string]$DisplayName, [object]$Configuration = $configuration, [switch]$DryRun)
    $actionContext = [pscustomobject]@{
        Configuration         = $Configuration
        DryRun                = [bool]$DryRun
        Origin                = 'enforcement'
        PermissionDisplayName = $DisplayName
        References            = [pscustomobject]@{ Account = $userId; Permission = $Permission }
    }
    $outputContext = [pscustomobject]@{
        AuditLogs   = [System.Collections.Generic.List[object]]::new()
        Success     = $null
        Permissions = [System.Collections.Generic.List[object]]::new()
    }
    $path = Join-Path $RepoPath "permissions\$Folder\$File"
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $stream = & {
        param($actionContext, $outputContext, $__path)
        $InformationPreference = 'SilentlyContinue'; $WarningPreference = 'Continue'; $ErrorActionPreference = 'Continue'
        . $__path
    } $actionContext $outputContext $path *>&1
    $stopwatch.Stop()
    $warnings = @($stream | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
    $errors = @($stream | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { "$_" })
    [pscustomobject]@{
        Success     = [bool]$outputContext.Success
        Seconds     = [math]::Round($stopwatch.Elapsed.TotalSeconds, 1)
        Audit       = (@($outputContext.AuditLogs | ForEach-Object { "$(if ($_.IsError) { 'ERROR: ' })$($_.Message)" }) -join ' | ')
        Warnings    = $warnings
        Errors      = $errors
        Permissions = @($outputContext.Permissions)
    }
}
function Write-RunDetail($Result) {
    Write-Log "      $($Result.Seconds) s | $($Result.Audit)"
    foreach ($w in @($Result.Warnings) + @($Result.Errors)) { Write-Log "      ! $w" 'DarkYellow' }
}
#endregion

if ($ResetRegionalOnly) {
    [void](Invoke-ExO 'Set-MailboxRegionalConfiguration' @{ Identity = $userId; Language = $UnsetFallbackLanguage; DateFormat = $UnsetFallbackDateFormat; TimeFormat = $UnsetFallbackTimeFormat; LocalizeDefaultFolderName = $true })
    $state = Get-Regional
    Write-Log "Regional configuration reset: [$($state.Language)] [$($state.DateFormat)] [$($state.TimeFormat)] [$($state.TimeZone)], calendar folder [$((Get-CalendarFolder).Name)]" 'Green'
    return
}

#region 0 + 1. Original state, read access via the beta Admin API
$original = [ordered]@{}
try {
    $calendar = Get-CalendarFolder
    Write-Check 'Get-MailboxFolderStatistics (FolderScope Calendar)' ([bool]$calendar) "calendar folder [$($calendar.Name)]"
    $original.CalendarName = "$($calendar.Name)"
    $original.CalendarDefault = Get-DefaultCalendarRights $calendar.Name
    Write-Check 'Get-MailboxFolderPermission (Default)' $true "Default has [$($original.CalendarDefault)]"
}
catch { Write-Check 'Calendar folder / permission read' $false (Get-FirstLine $_) }
try {
    $autoReply = Get-AutoReply
    $original.AutoReply = [ordered]@{
        AutoReplyState  = "$($autoReply.AutoReplyState)"
        InternalMessage = "$($autoReply.InternalMessage)"
        ExternalMessage = "$($autoReply.ExternalMessage)"
        StartTime       = "$($autoReply.StartTime)"
        EndTime         = "$($autoReply.EndTime)"
    }
    Write-Check 'Get-MailboxAutoReplyConfiguration' $true "state [$($autoReply.AutoReplyState)]"
}
catch { Write-Check 'Get-MailboxAutoReplyConfiguration' $false (Get-FirstLine $_) }
try {
    $regional = Get-Regional
    $original.Regional = [ordered]@{
        Language   = "$($regional.Language)"
        DateFormat = "$($regional.DateFormat)"
        TimeFormat = "$($regional.TimeFormat)"
        TimeZone   = "$($regional.TimeZone)"
    }
    Write-Check 'Get-MailboxRegionalConfiguration' $true "[$($regional.Language)] [$($regional.DateFormat)] [$($regional.TimeFormat)] [$($regional.TimeZone)]"
}
catch { Write-Check 'Get-MailboxRegionalConfiguration' $false (Get-FirstLine $_) }
$original | ConvertTo-Json -Depth 5 | Set-Content -LiteralPath (Join-Path $runFolder 'original-state.json')
if (-not ($original.Contains('CalendarDefault') -and $original.Contains('AutoReply') -and $original.Contains('Regional'))) {
    Write-Log 'FATAL: original state could not be read completely, nothing is changed' 'Red'
    return
}
#endregion

try {
    #region 2. folderPermission
    Write-Log '--- folderPermission' 'Cyan'
    $list = Invoke-ConnectorScript -Folder 'folderPermission' -File 'permissions.ps1'
    Write-Check 'folderPermission/permissions.ps1' ($list.Permissions.Count -eq 4) "$($list.Permissions.Count) permissions"
    foreach ($permission in $list.Permissions) {
        $id = $permission.identification
        $result = Invoke-ConnectorScript -Folder 'folderPermission' -File 'grantPermission.ps1' -Permission ([pscustomobject]$id) -DisplayName $permission.displayName
        $rights = try { Get-DefaultCalendarRights (Get-CalendarFolder).Name } catch { "read failed: $(Get-FirstLine $_)" }
        Write-Check "folderPermission grant $($id.mailboxFolderAccessRight)" ($result.Success -and $rights -eq $id.mailboxFolderAccessRight) "Default now has [$rights]"
        Write-RunDetail $result
    }
    $last = $list.Permissions | Select-Object -Last 1
    $again = Invoke-ConnectorScript -Folder 'folderPermission' -File 'grantPermission.ps1' -Permission ([pscustomobject]$last.identification) -DisplayName $last.displayName
    Write-Check "folderPermission grant $($last.identification.mailboxFolderAccessRight) again (idempotent)" $again.Success "$($again.Seconds) s"
    if (-not $again.Success) { Write-RunDetail $again }
    $first = $list.Permissions | Select-Object -First 1
    $before = Get-DefaultCalendarRights (Get-CalendarFolder).Name
    $dry = Invoke-ConnectorScript -Folder 'folderPermission' -File 'grantPermission.ps1' -Permission ([pscustomobject]$first.identification) -DisplayName $first.displayName -DryRun
    $after = Get-DefaultCalendarRights (Get-CalendarFolder).Name
    Write-Check 'folderPermission DryRun changes nothing' ($dry.Success -and $before -eq $after) "before [$before], after [$after]"
    #endregion

    #region 3. outOfOffice
    Write-Log '--- outOfOffice' 'Cyan'
    $list = Invoke-ConnectorScript -Folder 'outOfOffice' -File 'permissions.ps1'
    Write-Check 'outOfOffice/permissions.ps1' ($list.Permissions.Count -eq 1) "$($list.Permissions.Count) permission(s)"
    $oofPermission = [pscustomobject]$list.Permissions[0].identification
    $oofName = $list.Permissions[0].displayName

    $empty = $configuration.PSObject.Copy(); $empty | Add-Member -NotePropertyName OutOfOfficeReply -NotePropertyValue '' -Force
    $result = Invoke-ConnectorScript -Folder 'outOfOffice' -File 'revokePermission.ps1' -Permission $oofPermission -DisplayName $oofName -Configuration $empty
    Write-Check 'outOfOffice revoke without OutOfOfficeReply fails' (-not $result.Success -and $result.Audit -like '*OutOfOfficeReply*') $result.Audit

    $marker = "HelloID test $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')"
    $withReply = $configuration.PSObject.Copy(); $withReply | Add-Member -NotePropertyName OutOfOfficeReply -NotePropertyValue "$marker`r`nRegel 2 met een é" -Force
    $result = Invoke-ConnectorScript -Folder 'outOfOffice' -File 'revokePermission.ps1' -Permission $oofPermission -DisplayName $oofName -Configuration $withReply
    $state = Get-AutoReply
    Write-Check 'outOfOffice revoke enables the reply' ($result.Success -and "$($state.AutoReplyState)" -eq 'Enabled' -and "$($state.InternalMessage)" -like "*$marker*" -and "$($state.ExternalMessage)" -like "*$marker*") "state [$($state.AutoReplyState)], internal message $("$($state.InternalMessage)".Length) chars"
    Write-Log "      internal message: $(("$($state.InternalMessage)" -replace '\s+', ' '))"
    Write-Check 'outOfOffice message keeps line break and é' ("$($state.InternalMessage)" -match 'Regel 2 met een é' -and "$($state.InternalMessage)" -match '<br') 'checked on the internal message'
    Write-RunDetail $result

    foreach ($round in 'grant', 'grant again') {
        $result = Invoke-ConnectorScript -Folder 'outOfOffice' -File 'grantPermission.ps1' -Permission $oofPermission -DisplayName $oofName
        $state = Get-AutoReply
        Write-Check "outOfOffice $round disables the reply" ($result.Success -and "$($state.AutoReplyState)" -eq 'Disabled') "state [$($state.AutoReplyState)], internal message $("$($state.InternalMessage)".Trim().Length) chars"
        Write-RunDetail $result
    }
    #endregion

    #region 4. regionalConfiguration
    Write-Log '--- regionalConfiguration' 'Cyan'
    $list = Invoke-ConnectorScript -Folder 'regionalConfiguration' -File 'permissions.ps1'
    Write-Check 'regionalConfiguration/permissions.ps1' ($list.Permissions.Count -ge 1) "$($list.Permissions.Count) permission(s)"
    foreach ($round in 'grant', 'grant again') {
        $permission = $list.Permissions[0]
        $result = Invoke-ConnectorScript -Folder 'regionalConfiguration' -File 'grantPermission.ps1' -Permission ([pscustomobject]$permission.identification) -DisplayName $permission.displayName
        $state = Get-Regional
        $ok = $result.Success -and "$($state.Language)" -eq 'nl-NL' -and "$($state.DateFormat)" -eq 'dd-MM-yy' -and "$($state.TimeFormat)" -eq 'H:mm' -and "$($state.TimeZone)" -eq 'W. Europe Standard Time'
        Write-Check "regionalConfiguration $round ($($permission.identification.Id))" $ok "[$($state.Language)] [$($state.DateFormat)] [$($state.TimeFormat)] [$($state.TimeZone)], $($result.Seconds) s"
        Write-RunDetail $result
    }
    $result = Invoke-ConnectorScript -Folder 'regionalConfiguration' -File 'grantPermission.ps1' -Permission ([pscustomobject]@{ Id = 'MailboxRegionalConfiguration-Unknown' }) -DisplayName 'Unknown'
    Write-Check 'regionalConfiguration unknown permission id fails' (-not $result.Success) $result.Audit
    try { Write-Log "INFO calendar folder name after LocalizeDefaultFolderName: [$((Get-CalendarFolder).Name)]" 'Cyan' } catch { }
    #endregion
}
catch {
    Write-Log "FATAL: $(Get-FirstLine $_) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
}
finally {
    #region restore
    Write-Log '--- restore original state' 'Cyan'
    try {
        $calendarNow = (Get-CalendarFolder).Name
        if ($original.Regional.Language) {
            $regionalParams = @{ Identity = $userId }
            foreach ($key in 'Language', 'DateFormat', 'TimeFormat', 'TimeZone') {
                if ($original.Regional[$key]) { $regionalParams[$key] = $original.Regional[$key] }
            }
            if ($calendarNow -ne $original.CalendarName) { $regionalParams.LocalizeDefaultFolderName = $true }
            [void](Invoke-ExO 'Set-MailboxRegionalConfiguration' $regionalParams)
            $state = Get-Regional
            $same = @('Language', 'DateFormat', 'TimeFormat', 'TimeZone' | Where-Object { "$($state.$_)" -ne $original.Regional[$_] }).Count -eq 0
            Write-Check 'Restore regional configuration' $same "[$($state.Language)] [$($state.DateFormat)] [$($state.TimeFormat)] [$($state.TimeZone)]"
        }
        else {
            # The mailbox had never been configured (all empty). Exchange cannot clear the configuration again, so the
            # closest state is the tenant default language with the default folder names localized back.
            [void](Invoke-ExO 'Set-MailboxRegionalConfiguration' @{ Identity = $userId; Language = $UnsetFallbackLanguage; DateFormat = $UnsetFallbackDateFormat; TimeFormat = $UnsetFallbackTimeFormat; LocalizeDefaultFolderName = $true })
            $state = Get-Regional
            $calendarAfter = (Get-CalendarFolder).Name
            Write-Check 'Restore regional configuration' ("$($state.Language)" -eq $UnsetFallbackLanguage -and $calendarAfter -eq $original.CalendarName) "was not configured (cannot be cleared); set to [$($state.Language)], calendar folder [$calendarAfter] (was [$($original.CalendarName)])"
        }
    }
    catch { Write-Check 'Restore regional configuration' $false (Get-FirstLine $_) }
    try {
        $calendarName = (Get-CalendarFolder).Name
        [void](Invoke-ExO 'Set-MailboxFolderPermission' @{ Identity = "$($userId):\$calendarName"; User = 'Default'; AccessRights = @($original.CalendarDefault -split ',') })
        $rights = Get-DefaultCalendarRights $calendarName
        Write-Check 'Restore calendar permission (Default)' ($rights -eq $original.CalendarDefault) "[$rights] on [$calendarName] (was [$($original.CalendarName)])"
    }
    catch { Write-Check 'Restore calendar permission (Default)' $false (Get-FirstLine $_) }
    try {
        $autoReplyParams = @{
            Identity        = $userId
            AutoReplyState  = $original.AutoReply.AutoReplyState
            InternalMessage = $original.AutoReply.InternalMessage
            ExternalMessage = $original.AutoReply.ExternalMessage
        }
        if ($original.AutoReply.AutoReplyState -eq 'Scheduled') {
            $autoReplyParams.StartTime = $original.AutoReply.StartTime
            $autoReplyParams.EndTime = $original.AutoReply.EndTime
        }
        [void](Invoke-ExO 'Set-MailboxAutoReplyConfiguration' $autoReplyParams)
        $state = Get-AutoReply
        Write-Check 'Restore auto reply' ("$($state.AutoReplyState)" -eq $original.AutoReply.AutoReplyState) "state [$($state.AutoReplyState)]"
    }
    catch { Write-Check 'Restore auto reply' $false (Get-FirstLine $_) }
    #endregion

    $failed = @($script:verdicts | Where-Object { -not $_.Pass })
    $script:verdicts | Export-Csv -LiteralPath (Join-Path $runFolder 'checks.csv') -NoTypeInformation
    Write-Log ("Result: {0} of {1} checks passed{2}" -f ($script:verdicts.Count - $failed.Count), $script:verdicts.Count, $(if ($failed) { " - FAIL: $(($failed.Check) -join '; ')" })) $(if ($failed) { 'Red' } else { 'Green' })
    Write-Log "Log: $logPath"
}
