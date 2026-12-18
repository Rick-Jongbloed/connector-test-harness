<#
.SYNOPSIS
    Read-only live check of the Entra (Graph) script fixes of commit dbbc8c1 (test tenant). Changes nothing: every
    PATCH/PUT/DELETE and every POST other than the token request and Graph $batch is blocked and logged as FAIL.
    Writes a PASS/FAIL line per check to results\<timestamp>_EntraLive\entra.log.

      1. Lists and imports with $batch: groups (permissions, import, sub import), teamChannels (permissions, import).
         No errors, and the static group import is compared with a direct member count for up to 5 groups.
      2. uniquenessCheck: values of the test user itself (update = unique), the same values for a new person
         (create = not unique), and values with ' + & # (create = unique, no 400).
      3. create.ps1 in DryRun without Exchange integration: correlation on the test user's employeeId, and a correlation
         value with ' + & # (no 400, account would be created).
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = '',
    [string]$TestInputPath = '',
    [int]$UserIndex = 0
)

# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }

# Windows PowerShell 5.1 does not always use TLS 1.2 by default
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_EntraLive"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$script:logPath = Join-Path $runFolder 'entra.log'
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $script:logPath -Value $line
}
$script:verdicts = [System.Collections.Generic.List[object]]::new()
function Write-Check([string]$Name, [bool]$Pass, [string]$Detail) {
    $script:verdicts.Add([pscustomobject]@{ Check = $Name; Pass = $Pass; Detail = $Detail })
    Write-Log ("{0} {1} | {2}" -f $(if ($Pass) { 'PASS' } else { 'FAIL' }), $Name, $Detail) $(if ($Pass) { 'Green' } else { 'Red' })
}
trap {
    Write-Log "FATAL: $(($_.Exception.Message -split "`r?`n")[0]) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    break
}

#region setup
$text = (Get-Content -LiteralPath $ActionContextPath -Raw).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$configuration = ($text | ConvertFrom-Json).Configuration
$configuration | Add-Member -NotePropertyName ExchangeOnlineIntegration -NotePropertyValue $false -Force
$configuration | Add-Member -NotePropertyName setManagerOnCreate -NotePropertyValue $false -Force
$ActionContext = [pscustomobject]@{ Configuration = $configuration }
$ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $RepoPath 'create.ps1'), [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
$script:graphToken = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate)
$graphHeaders = @{ Authorization = "Bearer $script:graphToken"; ConsistencyLevel = 'eventual' }
$userId = "$(@((Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json).Users)[$UserIndex].Id)".Trim()
$testUser = Invoke-RestMethod -Uri "https://graph.microsoft.com/v1.0/users/$($userId)?`$select=id,displayName,userPrincipalName,mail,mailNickname,employeeId,proxyAddresses" -Headers $graphHeaders
$domain = ($testUser.userPrincipalName -split '@')[1]
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Repo $branch@$commit | test user $($testUser.userPrincipalName) employeeId [$($testUser.employeeId)]" 'Cyan'

# Safety net: the connector scripts may only read
$script:blocked = [System.Collections.Generic.List[string]]::new()
function global:Invoke-RestMethod {
    [CmdletBinding()]
    param($Uri, $Method = 'GET', $Headers, $Body, $ContentType, [switch]$UseBasicParsing, $TimeoutSec)
    $isRead = "$Method" -eq 'GET' -or "$Uri" -like '*login.microsoftonline.com*' -or "$Uri" -like '*/$batch'
    if (-not $isRead) {
        $script:blocked.Add("$Method $Uri")
        throw "Blocked by the read-only test: $Method $Uri"
    }
    $params = @{ Uri = $Uri; Method = $Method }
    if ($Headers) { $params.Headers = $Headers }
    if ($Body) { $params.Body = $Body }
    if ($ContentType) { $params.ContentType = $ContentType }
    Microsoft.PowerShell.Utility\Invoke-RestMethod @params -ErrorAction Stop
}

function Invoke-ConnectorScript {
    param([string]$Path, [hashtable]$Context = @{}, [object]$Person = $null)
    $actionContext = [pscustomobject]@{
        Configuration            = $configuration
        DryRun                   = [bool]$Context.DryRun
        Origin                   = 'enforcement'
        Operation                = $(if ($Context.Operation) { $Context.Operation } else { 'create' })
        PermissionDisplayName    = ''
        References               = [pscustomobject]@{ Account = $Context.Account; ManagerAccount = $null; Permission = $null }
        Data                     = $(if ($Context.Data) { [pscustomobject]$Context.Data } else { [pscustomobject]@{} })
        CorrelationConfiguration = [pscustomobject]@{ Enabled = $true; AccountField = 'employeeId'; PersonFieldValue = $Context.CorrelationValue }
    }
    $outputContext = [pscustomobject]@{
        Data = $(if ($Context.Data) { [pscustomobject]$Context.Data } else { [pscustomobject]@{} }); PreviousData = [pscustomobject]@{}
        AuditLogs = [System.Collections.Generic.List[object]]::new(); AccountReference = $null; Success = $false; AccountCorrelated = $false
        Permissions = [System.Collections.Generic.List[object]]::new(); SubPermissions = [System.Collections.Generic.List[object]]::new()
        NonUniqueFields = [System.Collections.Generic.List[string]]::new()
    }
    $personContext = $Person
    $stopwatch = [System.Diagnostics.Stopwatch]::StartNew()
    $stream = & {
        param($actionContext, $outputContext, $personContext, $__path)
        $InformationPreference = 'SilentlyContinue'; $WarningPreference = 'Continue'; $ErrorActionPreference = 'Continue'
        . $__path
    } $actionContext $outputContext $personContext (Join-Path $RepoPath $Path) *>&1
    $stopwatch.Stop()
    [pscustomobject]@{
        Seconds          = [math]::Round($stopwatch.Elapsed.TotalSeconds, 1)
        Success          = [bool]$outputContext.Success
        Audit            = (@($outputContext.AuditLogs | ForEach-Object { "$(if ($_.IsError) { 'ERROR: ' })$($_.Message)" }) -join ' | ')
        Errors           = @($stream | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] } | ForEach-Object { "$_" })
        Warnings         = @($stream | Where-Object { $_ -is [System.Management.Automation.WarningRecord] } | ForEach-Object { $_.Message })
        Output           = @($stream | Where-Object { $_ -isnot [System.Management.Automation.InformationRecord] -and $_ -isnot [System.Management.Automation.WarningRecord] -and $_ -isnot [System.Management.Automation.ErrorRecord] -and $null -ne $_ })
        Permissions      = @($outputContext.Permissions)
        NonUniqueFields  = @($outputContext.NonUniqueFields)
        AccountReference = $outputContext.AccountReference
        Correlated       = [bool]$outputContext.AccountCorrelated
    }
}
function Write-Detail($Result) {
    foreach ($m in @($Result.Errors) + @($Result.Warnings | Where-Object { $_ -notmatch '^Retry' })) { Write-Log "      ! $(($m -split "`r?`n")[0])" 'DarkYellow' }
}
#endregion

#region 1. Lists and imports
Write-Log '--- lists and imports ($batch)' 'Cyan'
$r = Invoke-ConnectorScript 'permissions\groups\permissions.ps1'
Write-Check 'groups/permissions.ps1' ($r.Errors.Count -eq 0 -and $r.Permissions.Count -gt 0) "$($r.Permissions.Count) groups, $($r.Seconds) s"; Write-Detail $r
$r = Invoke-ConnectorScript 'permissions\groups\importPermission.ps1'
$imported = @($r.Output)
Write-Check 'groups/importPermission.ps1' ($r.Errors.Count -eq 0 -and $imported.Count -gt 0) "$($imported.Count) groups with members, $($r.Seconds) s"; Write-Detail $r
foreach ($entry in ($imported | Sort-Object { @($_.AccountReferences).Count } -Descending | Select-Object -First 5)) {
    $groupId = $entry.PermissionReference.Id
    $direct = [System.Collections.Generic.List[string]]::new()
    $uri = "https://graph.microsoft.com/v1.0/groups/$groupId/members/microsoft.graph.user?`$select=id&`$top=999"
    do { $page = Invoke-RestMethod -Uri $uri -Headers $graphHeaders; @($page.value) | ForEach-Object { $direct.Add($_.id) }; $uri = $page.'@odata.nextLink' } while ($uri)
    $fromImport = @($entry.AccountReferences)
    $same = ($fromImport.Count -eq $direct.Count) -and (@($direct | Where-Object { $_ -notin $fromImport }).Count -eq 0)
    Write-Check "import = direct members: $($entry.DisplayName)" $same "import $($fromImport.Count), direct $($direct.Count)"
}
$r = Invoke-ConnectorScript 'permissions\groups\subPermissionsImport.ps1'
Write-Check 'groups/subPermissionsImport.ps1' ($r.Errors.Count -eq 0) "$(@($r.Output).Count) items (0 is fine without department_* groups), $($r.Seconds) s"; Write-Detail $r
$r = Invoke-ConnectorScript 'permissions\teamChannels\permissions.ps1'
Write-Check 'teamChannels/permissions.ps1' ($r.Errors.Count -eq 0) "$($r.Permissions.Count) channel permissions, $($r.Seconds) s"; Write-Detail $r
$r = Invoke-ConnectorScript 'permissions\teamChannels\importPermission.ps1'
Write-Check 'teamChannels/importPermission.ps1' ($r.Errors.Count -eq 0) "$(@($r.Output).Count) items, $($r.Seconds) s"; Write-Detail $r
#endregion

#region 2. uniquenessCheck
Write-Log '--- uniquenessCheck' 'Cyan'
$ownData = @{ userPrincipalName = $testUser.userPrincipalName; mail = $testUser.mail; mailNickname = $testUser.mailNickname
    exchangeOnline = [pscustomobject]@{ emailAddresses = @($testUser.proxyAddresses) } }
$r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'update'; Account = $userId; Data = $ownData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $testUser.employeeId } })
Write-Check 'uniqueness: own values on update = unique' ($r.Success -and $r.NonUniqueFields.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')], $($r.Seconds) s"; Write-Detail $r
$special = "o'brien+test&x#1"
$r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; Data = $ownData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $special } })
$expected = @('userPrincipalName', 'mail', 'mailNickname') | Where-Object { $ownData[$_] }
Write-Check 'uniqueness: same values for a new person = not unique' ($r.Success -and @($expected | Where-Object { $_ -notin $r.NonUniqueFields }).Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')] (correlation value with ' + & #)"; Write-Detail $r
$newData = @{ userPrincipalName = "$special@$domain"; mail = "$special@$domain"; mailNickname = 'helloid.test.unique'
    exchangeOnline = [pscustomobject]@{ emailAddresses = @("SMTP:$special@$domain") } }
$r = Invoke-ConnectorScript 'uniquenessCheck.ps1' @{ Operation = 'create'; Data = $newData } ([pscustomobject]@{ Person = [pscustomobject]@{ ExternalId = $special } })
Write-Check "uniqueness: values with ' + & # = unique, no error" ($r.Success -and $r.NonUniqueFields.Count -eq 0 -and $r.Errors.Count -eq 0) "non-unique: [$($r.NonUniqueFields -join ', ')]"; Write-Detail $r
#endregion

#region 3. create.ps1 DryRun
Write-Log '--- create.ps1 (DryRun, no Exchange integration)' 'Cyan'
$createData = @{ displayName = $testUser.displayName; userPrincipalName = $testUser.userPrincipalName; employeeId = $testUser.employeeId }
if ($testUser.employeeId) {
    $r = Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $testUser.employeeId; Data = $createData }
    Write-Check 'create: correlates on employeeId' ($r.Success -and $r.Correlated -and $r.AccountReference -eq $userId) "AccountReference [$($r.AccountReference)], $($r.Audit)"; Write-Detail $r
}
else { Write-Log "SKIP create correlation: test user has no employeeId" 'Yellow' }
$r = Invoke-ConnectorScript 'create.ps1' @{ DryRun = $true; CorrelationValue = $special; Data = @{ displayName = 'HelloID test'; userPrincipalName = "helloid.test@$domain"; employeeId = $special } }
Write-Check "create: correlation value with ' + & # = no error, would create" ($r.Success -and -not $r.Correlated -and $r.Errors.Count -eq 0 -and $r.Audit -notmatch 'ERROR') "$($r.Audit)"; Write-Detail $r
#endregion

Write-Check 'no write calls made' ($script:blocked.Count -eq 0) "$(if ($script:blocked.Count) { $script:blocked -join ' | ' } else { 'only GET, token and $batch' })"
$failed = @($script:verdicts | Where-Object { -not $_.Pass })
$script:verdicts | Export-Csv -LiteralPath (Join-Path $runFolder 'checks.csv') -NoTypeInformation
Write-Log ("Result: {0} of {1} checks passed{2}" -f ($script:verdicts.Count - $failed.Count), $script:verdicts.Count, $(if ($failed) { " - FAIL: $(($failed.Check) -join '; ')" })) $(if ($failed) { 'Red' } else { 'Green' })
Write-Log "Log: $script:logPath"
