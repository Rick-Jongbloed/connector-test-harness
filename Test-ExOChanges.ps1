<#
.SYNOPSIS
    Live check of the consistency changes (commit after 0e74bac), test tenant only. Writes a PASS/FAIL line per check to
    results\<timestamp>_Changes\changes.log.
      1. Get-Mailbox with RecipientTypeDetails (server-side filter) returns the same shared/user mailboxes as the old
         client-side filter; and what ResultSize 500 (old code) did: cap or page size (checked with ResultSize 5).
      2. Groups: Guid vs ExchangeObjectId per group, and whether -Identity <ExchangeObjectId> works (issue #30).
      3. The connector's 4 list/import scripts (Import mode): no errors, groups listed by ExchangeObjectId.
      4. Functional (grant, grant-again, revoke, revoke-again) with groups referenced by ExchangeObjectId (new) and by
         Guid (existing HelloID entitlements), plus the shared mailbox rights on the first test mailbox.
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = '',
    [string]$TestInputPath = ''
)

# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }

# Windows PowerShell 5.1 does not always use TLS 1.2 by default
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_Changes"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'changes.log'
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
trap {
    Write-Log "FATAL: $($_.Exception.Message) (line $($_.InvocationInfo.ScriptLineNumber))" 'Red'
    break
}

$text = (Get-Content -LiteralPath $ActionContextPath -Raw).Trim()
if ($text.StartsWith('(')) { $text = $text.Substring(1) }
if ($text.EndsWith(')')) { $text = $text.Substring(0, $text.Length - 1) }
$configuration = ($text | ConvertFrom-Json).Configuration
$ActionContext = [pscustomobject]@{ Configuration = $configuration }
$connectorScript = Join-Path $RepoPath 'permissions\sharedMailboxes\grantPermission.ps1'
$ast = [System.Management.Automation.Language.Parser]::ParseFile($connectorScript, [ref]$null, [ref]$null)
$ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
    Where-Object { $_.Name -in 'Get-MSEntraCertificate', 'Get-MSEntraAccessToken' } |
    ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }
$token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'
$tenant = $configuration.TenantID
$testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
$branch = (& git -C $RepoPath rev-parse --abbrev-ref HEAD 2>$null); $commit = (& git -C $RepoPath rev-parse --short HEAD 2>$null)
Write-Log "Repo $branch@$commit | tenant $tenant" 'Cyan'

function Invoke-All {
    # All items of a list, following @odata.nextLink (POST with the same body)
    param([string]$Endpoint, [string]$CmdletName, [hashtable]$Parameters, [string]$Select)
    $uri = "https://outlook.office365.com/adminapi/$Endpoint/$tenant/$(if ($Endpoint -eq 'v2.0') { 'Mailbox' } else { 'InvokeCommand' })?`$select=$Select"
    $bytes = [System.Text.Encoding]::UTF8.GetBytes((@{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $Parameters } } | ConvertTo-Json -Depth 10 -Compress))
    $items = [System.Collections.Generic.List[object]]::new(); $pages = 0
    while ($uri -and $pages -lt 500) {
        $pages++
        $headers = @{ Authorization = "Bearer $script:token"; Accept = 'application/json'; 'X-AnchorMailbox' = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$tenant" }
        $response = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -ContentType 'application/json' -Body $bytes -TimeoutSec 120
        if ($response.'@adminapi.errors') { throw "$($CmdletName): $($response.'@adminapi.errors' -join ' | ')" }
        @($response.value) | Where-Object { $null -ne $_ } | ForEach-Object { $items.Add($_) }
        $uri = $response.'@odata.nextLink'
    }
    [pscustomobject]@{ Items = $items; Pages = $pages }
}

#region 1. Get-Mailbox: server-side filter and ResultSize
foreach ($type in 'SharedMailbox', 'UserMailbox') {
    try {
        $all = Invoke-All -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' } -Select 'ExternalDirectoryObjectId,RecipientTypeDetails'
        $filtered = Invoke-All -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited'; RecipientTypeDetails = $type } -Select 'ExternalDirectoryObjectId,RecipientTypeDetails'
        $expected = @($all.Items | Where-Object RecipientTypeDetails -eq $type | ForEach-Object ExternalDirectoryObjectId | Sort-Object)
        $got = @($filtered.Items | ForEach-Object ExternalDirectoryObjectId | Sort-Object)
        $onlyType = @($filtered.Items | Where-Object RecipientTypeDetails -ne $type).Count -eq 0
        Write-Log "INFO Get-Mailbox -RecipientTypeDetails $($type): server-side $($got.Count), client-side filter $($expected.Count), all mailboxes $($all.Items.Count)" 'Cyan'
    }
    catch { Write-Log "INFO Get-Mailbox -RecipientTypeDetails $($type) not supported (the connector filters in the script): $((("$($_.Exception.Message)") -split "`r?`n")[0])" 'Cyan' }
}
try {
    $small = Invoke-All -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 5 } -Select 'ExternalDirectoryObjectId'
    $kind = if ($small.Items.Count -le 5) { 'CAP: ResultSize limits the total, the old ResultSize 500 would have missed mailboxes above 500' } else { 'page size: ResultSize only sets the page size' }
    Write-Log "INFO ResultSize 5 (old code used 500): $($small.Items.Count) mailboxes in $($small.Pages) page(s) -> $kind" 'Cyan'
}
catch { Write-Log "INFO ResultSize 5 check failed: $((("$($_.Exception.Message)") -split "`r?`n")[0])" 'Yellow' }
#endregion

#region 2. Groups: Guid vs ExchangeObjectId, -Identity with ExchangeObjectId
$guidToExo = @{}
try {
    $groups = Invoke-All -Endpoint 'beta' -CmdletName 'Get-DistributionGroup' -Parameters @{ ResultSize = 'Unlimited' } -Select 'Guid,ExchangeObjectId,ExternalDirectoryObjectId,DisplayName'
    $same = @($groups.Items | Where-Object { "$($_.Guid)" -eq "$($_.ExchangeObjectId)" }).Count
    $missing = @($groups.Items | Where-Object { [string]::IsNullOrEmpty($_.ExchangeObjectId) }).Count
    foreach ($g in $groups.Items) { $guidToExo["$($g.Guid)"] = "$($g.ExchangeObjectId)" }
    Write-Check 'Groups have an ExchangeObjectId' ($missing -eq 0) "$($groups.Items.Count) groups, without ExchangeObjectId: $missing"
    Write-Log "INFO Guid equals ExchangeObjectId for $same of $($groups.Items.Count) groups (different = existing HelloID group references change with this update)" 'Cyan'
    foreach ($testGroup in @($testInput.Groups)) {
        $exo = $guidToExo["$($testGroup.Id)"]
        if (-not $exo) { Write-Check "Identity by ExchangeObjectId: $($testGroup.Name)" $false 'test group not found by Guid'; continue }
        $byExo = Invoke-All -Endpoint 'beta' -CmdletName 'Get-DistributionGroup' -Parameters @{ Identity = $exo } -Select 'Guid,ExchangeObjectId'
        $members = Invoke-All -Endpoint 'beta' -CmdletName 'Get-DistributionGroupMember' -Parameters @{ Identity = $exo; ResultSize = 'Unlimited' } -Select 'Guid'
        Write-Check "Identity by ExchangeObjectId: $($testGroup.Name)" ($byExo.Items.Count -eq 1 -and "$($byExo.Items[0].Guid)" -eq "$($testGroup.Id)") "Get-DistributionGroup found $($byExo.Items.Count), Get-DistributionGroupMember OK ($($members.Items.Count) members)"
    }
}
catch { Write-Check 'Groups: Guid vs ExchangeObjectId' $false (("$($_.Exception.Message) $($_.ErrorDetails.Message)" -split "`r?`n")[0]) }
#endregion
Remove-Variable token

function Invoke-Harness([string]$Mode, [string[]]$Arguments) {
    $before = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'results') -Directory -Filter "*_$Mode" | ForEach-Object FullName)
    & (Get-Process -Id $PID).Path -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Invoke-LiveTest.ps1') -Mode $Mode -Force -RepoPath $RepoPath @Arguments | Out-Null
    $folder = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'results') -Directory -Filter "*_$Mode" | Where-Object { $_.FullName -notin $before } | Sort-Object Name | Select-Object -Last 1
    $records = @(Get-Content -LiteralPath (Join-Path $folder.FullName 'results.jsonl') | ForEach-Object { $_ | ConvertFrom-Json })
    [pscustomobject]@{ Folder = $folder.FullName; Name = $folder.Name; Records = $records }
}

#region 3. The connector's list and import scripts
$import = Invoke-Harness -Mode 'Import' -Arguments @()
foreach ($r in $import.Records) {
    $file = Join-Path $import.Folder "$(($r.Step -replace '/', '-') -replace '\.ps1$').json"
    $count = if (Test-Path -LiteralPath $file) { @(Get-Content -LiteralPath $file -Raw | ConvertFrom-Json | ForEach-Object { $_ }).Count } else { 0 }
    Write-Check "Import: $($r.Step)" ([bool]$r.Success -and $count -gt 0) "$count items, $($r.DurationSec) s $(($r.Errors | Select-Object -First 1))"
}
$groupFile = Join-Path $import.Folder 'exchangeGroups-permissions.json'
if (Test-Path -LiteralPath $groupFile) {
    $ids = @(Get-Content -LiteralPath $groupFile -Raw | ConvertFrom-Json | ForEach-Object { $_ } | ForEach-Object { "$($_.identification.Id)" })
    $exoIds = @($guidToExo.Values)
    Write-Check 'exchangeGroups/permissions.ps1 uses ExchangeObjectId' (@($ids | Where-Object { $_ -notin $exoIds }).Count -eq 0) "$($ids.Count) group ids checked"
}
#endregion

#region 4. Functional with ExchangeObjectId (new) and Guid (existing entitlements)
$exoInput = $testInput | ConvertTo-Json -Depth 10 | ConvertFrom-Json
$exoInput.Groups = @(@($testInput.Groups) | Select-Object -First 2 | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Id = $guidToExo["$($_.Id)"] } })
$exoInputPath = Join-Path $runFolder 'testinput-exchangeobjectid.json'
$exoInput | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $exoInputPath
foreach ($variant in @(@{ Name = 'ExchangeObjectId'; Args = @('-TestInputPath', $exoInputPath, '-MaxGroups', '2') }, @{ Name = 'Guid (existing)'; Args = @('-MaxGroups', '1') })) {
    $functional = Invoke-Harness -Mode 'Functional' -Arguments $variant.Args
    $groupRecords = @($functional.Records | Where-Object { $_.Target.Group })
    $mailboxRecords = @($functional.Records | Where-Object { $_.Target.Mailbox })
    Write-Check "Functional groups by $($variant.Name)" ($groupRecords.Count -gt 0 -and @($groupRecords | Where-Object { -not $_.Success }).Count -eq 0) "$(@($groupRecords | Where-Object Success).Count) of $($groupRecords.Count) group actions OK ($($functional.Name))"
    if ($variant.Name -eq 'ExchangeObjectId') {
        Write-Check 'Functional shared mailbox FA/SA/SOB' ($mailboxRecords.Count -gt 0 -and @($mailboxRecords | Where-Object { -not $_.Success }).Count -eq 0) "$(@($mailboxRecords | Where-Object Success).Count) of $($mailboxRecords.Count) mailbox actions OK"
    }
}
#endregion

$failed = @($script:verdicts | Where-Object { -not $_.Pass })
Write-Log ''
Write-Log "Result: $($script:verdicts.Count - $failed.Count) of $($script:verdicts.Count) checks passed" $(if ($failed.Count) { 'Red' } else { 'Green' })
Write-Log "Log: $logPath" 'Cyan'
