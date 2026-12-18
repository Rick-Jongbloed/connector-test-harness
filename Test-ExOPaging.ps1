<#
.SYNOPSIS
    Read-only probe (changes nothing): does the Exchange Admin API page large results with '@odata.nextLink', and how?
    Per case: all items without paging, then the same call with 'Prefer: odata.maxpagesize=<PageSize>' following
    '@odata.nextLink' (POST with the same body). Also checks whether a $batch sub-response carries '@odata.nextLink'.
    With -Prepare (changes test data, test tenant only): first adds ALL test users from testinput.json to the first test
    group and gives them Full Access + Send As on the first test mailbox, so members and permissions exceed the page
    size; afterwards everything is removed again (unless -KeepTestData).
    Output: console and results\<timestamp>_Paging\paging.log
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = '',
    [string]$TestInputPath = '',
    [int]$PageSize = 2,
    [switch]$Prepare,
    [switch]$KeepTestData
)

# Windows PowerShell 5.1 leaves $PSScriptRoot empty in the parameter defaults of an advanced script: resolve here
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }

# Windows PowerShell 5.1 does not always use TLS 1.2 by default
[System.Net.ServicePointManager]::SecurityProtocol = [System.Net.ServicePointManager]::SecurityProtocol -bor [System.Net.SecurityProtocolType]::Tls12

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_Paging"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'paging.log'
function Write-Log([string]$Text, [string]$Color = 'Gray') {
    $line = "$(Get-Date -Format 'HH:mm:ss') $Text"
    Write-Host $line -ForegroundColor $Color
    Add-Content -LiteralPath $logPath -Value $line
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
$mailbox = @($testInput.SharedMailboxes)[0]
$testGroup = @($testInput.Groups)[0]
$users = @($testInput.Users)

function New-Headers([int]$MaxPageSize) {
    $h = @{ Authorization = "Bearer $script:token"; Accept = 'application/json'; 'client-request-id' = [guid]::NewGuid().ToString()
            'X-AnchorMailbox' = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$tenant" }
    if ($MaxPageSize -gt 0) { $h['Prefer'] = "odata.maxpagesize=$MaxPageSize" }
    $h
}

function Invoke-Paged {
    # Returns all items + number of pages, following @odata.nextLink with a POST of the same body
    param([string]$Uri, [hashtable]$Body, [int]$MaxPageSize)
    $items = [System.Collections.Generic.List[object]]::new()
    $pages = 0
    $firstNext = $null
    $bytes = [System.Text.Encoding]::UTF8.GetBytes(($Body | ConvertTo-Json -Depth 10 -Compress))
    $next = $Uri
    while ($next -and $pages -lt 200) {
        $pages++
        $response = Invoke-RestMethod -Uri $next -Method Post -Headers (New-Headers $MaxPageSize) -ContentType 'application/json' -Body $bytes -TimeoutSec 120
        if ($response.'@adminapi.errors') { throw "errors: $($response.'@adminapi.errors' -join ' | ')" }
        @($response.value) | ForEach-Object { $items.Add($_) }
        $next = $response.'@odata.nextLink'
        if ($pages -eq 1 -and $next) { $firstNext = $next }
    }
    [pscustomobject]@{ Items = $items; Pages = $pages; FirstNext = $firstNext }
}

function Test-Case {
    param([string]$Name, [string]$Endpoint, [string]$CmdletName, [hashtable]$Parameters, [string]$Select, [string]$KeyProperty)
    try {
        $uri = "https://outlook.office365.com/adminapi/$Endpoint/$tenant/$(if ($Endpoint -eq 'v2.0') { 'Mailbox' } else { 'InvokeCommand' })?`$select=$Select"
        $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $Parameters } }
        $all = Invoke-Paged -Uri $uri -Body $body -MaxPageSize 0
        $paged = Invoke-Paged -Uri $uri -Body $body -MaxPageSize $PageSize
        $keysAll = @($all.Items | ForEach-Object { "$($_.$KeyProperty)" } | Sort-Object)
        $keysPaged = @($paged.Items | ForEach-Object { "$($_.$KeyProperty)" } | Sort-Object)
        $same = ($keysAll -join '|') -eq ($keysPaged -join '|')
        $nextShape = if ($paged.FirstNext) { ($paged.FirstNext -replace [regex]::Escape($tenant), '{tenant}') } else { '-' }
        $color = if ($paged.Pages -gt 1 -and $same) { 'Green' } elseif ($paged.Pages -eq 1) { 'Yellow' } else { 'Red' }
        Write-Log ("{0,-34} without paging: {1,4} items in {2} page(s) | maxpagesize {3}: {4,4} items in {5,3} pages | same set: {6}" -f $Name, $all.Items.Count, $all.Pages, $PageSize, $paged.Items.Count, $paged.Pages, $same) $color
        Write-Log "    nextLink: $nextShape" 'DarkGray'
    }
    catch {
        Write-Log ("{0,-34} FAILED: {1}" -f $Name, (("$($_.Exception.Message) $($_.ErrorDetails.Message)" -split "`r?`n")[0])) 'Red'
    }
}

function Invoke-Write([string]$CmdletName, [hashtable]$Parameters) {
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = ($Parameters + @{ ErrorAction = 'Stop' }) } } | ConvertTo-Json -Depth 10 -Compress
    $response = Invoke-RestMethod -Uri "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand" -Method Post -Headers (New-Headers 0) -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60
    if ($response.'@adminapi.errors') { throw ($response.'@adminapi.errors' -join ' | ') }
}
function Set-TestData([bool]$Add) {
    $verb = if ($Add) { 'Add' } else { 'Remove' }
    $ok = 0; $skipped = 0
    foreach ($user in $users) {
        $calls = @(
            @{ Cmdlet = "$verb-DistributionGroupMember"; Parameters = @{ Identity = $testGroup.Id; Member = $user.Id; Confirm = $false } }
            @{ Cmdlet = "$verb-MailboxPermission"; Parameters = @{ Identity = $mailbox.Id; User = $user.Id; AccessRights = 'FullAccess'; InheritanceType = 'All'; Confirm = $false } + $(if ($Add) { @{ AutoMapping = $false } } else { @{} }) }
            @{ Cmdlet = "$verb-RecipientPermission"; Parameters = @{ Identity = $mailbox.Id; Trustee = $user.Id; AccessRights = 'SendAs'; Confirm = $false } }
        )
        foreach ($call in $calls) {
            try { Invoke-Write -CmdletName $call.Cmdlet -Parameters $call.Parameters; $ok++ }
            catch {
                $message = (("$($_.Exception.Message) $($_.ErrorDetails.Message)" -split "`r?`n")[0])
                if ($message -match 'already|isn''t a member|NotFound|Can''t remove') { $skipped++ } else { Write-Log "    $($call.Cmdlet) $($user.Name): $message" 'Yellow' }
            }
        }
    }
    Write-Log "$verb test data: $ok calls OK, $skipped already in the desired state ($($users.Count) users, group $($testGroup.Name), mailbox $($mailbox.Name))" 'Cyan'
}

if ($Prepare) {
    Write-Log "PREPARE: all $($users.Count) test users into group $($testGroup.Name) + Full Access and Send As on $($mailbox.Name)" 'Yellow'
    Set-TestData -Add $true
    Write-Log 'Waiting 60 seconds so the changes are visible everywhere' 'Cyan'
    Start-Sleep -Seconds 60
}

Write-Log "Paging probe, Prefer: odata.maxpagesize=$PageSize (read-only)" 'Cyan'
Test-Case -Name 'v2.0 Get-Mailbox' -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' } -Select 'ExternalDirectoryObjectId' -KeyProperty 'ExternalDirectoryObjectId'
Test-Case -Name 'beta Get-DistributionGroup' -Endpoint 'beta' -CmdletName 'Get-DistributionGroup' -Parameters @{ ResultSize = 'Unlimited' } -Select 'Guid' -KeyProperty 'Guid'
Test-Case -Name "beta Get-MailboxPermission" -Endpoint 'beta' -CmdletName 'Get-MailboxPermission' -Parameters @{ Identity = $mailbox.Id; ResultSize = 'Unlimited' } -Select 'User,AccessRights' -KeyProperty 'User'
Test-Case -Name "beta Get-RecipientPermission" -Endpoint 'beta' -CmdletName 'Get-RecipientPermission' -Parameters @{ Identity = $mailbox.Id; ResultSize = 'Unlimited' } -Select 'Trustee,AccessRights' -KeyProperty 'Trustee'

# Group members: the prepared test group, or else the group with the most members
$best = $null; $bestCount = -1
if (-not $Prepare) {
$groupList = Invoke-Paged -Uri "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand?`$select=Guid,DisplayName" -Body @{ CmdletInput = @{ CmdletName = 'Get-DistributionGroup'; Parameters = @{ ResultSize = 'Unlimited' } } } -MaxPageSize 0
foreach ($group in @($groupList.Items)) {
    $members = Invoke-Paged -Uri "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand?`$select=Guid" -Body @{ CmdletInput = @{ CmdletName = 'Get-DistributionGroupMember'; Parameters = @{ Identity = $group.Guid; ResultSize = 'Unlimited' } } } -MaxPageSize 0
    if ($members.Items.Count -gt $bestCount) { $best = $group; $bestCount = $members.Items.Count }
}
}
if ($Prepare) { $best = [pscustomobject]@{ Guid = $testGroup.Id; DisplayName = $testGroup.Name }; $bestCount = $users.Count }
Write-Log "Group with the most members: $($best.DisplayName) ($bestCount members)"
if ($best) {
    Test-Case -Name 'beta Get-DistributionGroupMember' -Endpoint 'beta' -CmdletName 'Get-DistributionGroupMember' -Parameters @{ Identity = $best.Guid; ResultSize = 'Unlimited' } -Select 'Guid' -KeyProperty 'Guid'
}

# $batch: does a sub-response carry @odata.nextLink when the sub-request asks for a small page size?
try {
    $sub = @(
        @{ id = '0'; method = 'POST'; url = "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand?`$select=User"; headers = @{ 'Content-Type' = 'application/json'; Prefer = "odata.maxpagesize=$PageSize" }; body = @{ CmdletInput = @{ CmdletName = 'Get-MailboxPermission'; Parameters = @{ Identity = $mailbox.Id; ResultSize = 'Unlimited' } } } }
        @{ id = '1'; method = 'POST'; url = "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand?`$select=Guid"; headers = @{ 'Content-Type' = 'application/json'; Prefer = "odata.maxpagesize=$PageSize" }; body = @{ CmdletInput = @{ CmdletName = 'Get-DistributionGroupMember'; Parameters = @{ Identity = "$($best.Guid)"; ResultSize = 'Unlimited' } } } }
    )
    $batch = Invoke-RestMethod -Uri "https://outlook.office365.com/adminapi/beta/$tenant/`$batch" -Method Post -Headers (New-Headers 0) -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes((@{ requests = $sub } | ConvertTo-Json -Depth 10 -Compress))) -TimeoutSec 120
    foreach ($r in @($batch.responses)) {
        $nl = $r.body.'@odata.nextLink'
        Write-Log ("batch sub-response {0}: status {1}, {2} items, nextLink: {3}" -f $r.id, $r.status, @($r.body.value).Count, $(if ($nl) { $nl -replace [regex]::Escape($tenant), '{tenant}' } else { '-' })) $(if ($nl) { 'Green' } else { 'Yellow' })
    }
}
catch {
    Write-Log "batch FAILED: $((("$($_.Exception.Message) $($_.ErrorDetails.Message)" -split "`r?`n")[0]))" 'Red'
}
# The connector's import scripts end to end: once normally and once with pages of $PageSize item(s), same result?
function Get-ImportSet([string]$Folder) {
    $set = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($name in 'sharedMailboxes-importPermission', 'exchangeGroups-importPermission') {
        $file = Join-Path $Folder "$name.json"
        if (-not (Test-Path -LiteralPath $file)) { continue }
        foreach ($permission in @(Get-Content -LiteralPath $file -Raw | ConvertFrom-Json | ForEach-Object { $_ })) {
            foreach ($account in @($permission.AccountReferences)) {
                [void]$set.Add("$name|$($permission.PermissionReference.Id)|$($permission.PermissionReference.Permission)|$account")
            }
        }
    }
    foreach ($name in 'sharedMailboxes-permissions', 'exchangeGroups-permissions') {
        $file = Join-Path $Folder "$name.json"
        if (-not (Test-Path -LiteralPath $file)) { continue }
        foreach ($permission in @(Get-Content -LiteralPath $file -Raw | ConvertFrom-Json | ForEach-Object { $_ })) {
            [void]$set.Add("$name|$($permission.identification.Id)|$($permission.identification.Permission)")
        }
    }
    , $set
}
if ($Prepare) {
    $runs = @{}
    foreach ($size in 0, $PageSize) {
        Write-Log "Import scripts of the connector, $(if ($size) { "pages of $size item(s)" } else { 'normal' })" 'Cyan'
        $before = @(Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'results') -Directory -Filter '*_Import' | ForEach-Object FullName)
        & (Get-Process -Id $PID).Path -NoProfile -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'Invoke-LiveTest.ps1') -Mode Import -LogApiCalls -TestPageSize $size -RepoPath $RepoPath | Out-Null
        $folder = Get-ChildItem -LiteralPath (Join-Path $PSScriptRoot 'results') -Directory -Filter '*_Import' | Where-Object { $_.FullName -notin $before } | Sort-Object Name | Select-Object -Last 1
        $api = @(Get-Content -LiteralPath (Join-Path $folder.FullName 'api.jsonl') | ForEach-Object { $_ | ConvertFrom-Json })
        # In the import, members and permissions are only read via $batch: a direct call for them is a next page
        $nextPages = @($api | Where-Object { $_.Cmdlet -in 'Get-DistributionGroupMember', 'Get-MailboxPermission', 'Get-RecipientPermission' }).Count
        $groupPages = @($api | Where-Object { $_.Cmdlet -eq 'Get-DistributionGroup' }).Count
        $mailboxPages = @($api | Where-Object { $_.Cmdlet -eq 'Get-Mailbox' }).Count
        $runs[$size] = Get-ImportSet -Folder $folder.FullName
        Write-Log ("    {0} assignments/permissions | next pages of members/permissions: {1} | Get-DistributionGroup calls: {2} | Get-Mailbox calls: {3} | {4}" -f $runs[$size].Count, $nextPages, $groupPages, $mailboxPages, $folder.Name)
    }
    $missing = @($runs[0] | Where-Object { -not $runs[$PageSize].Contains($_) })
    $extra = @($runs[$PageSize] | Where-Object { -not $runs[0].Contains($_) })
    $prepared = @($runs[$PageSize] | Where-Object { $_ -like "exchangeGroups-importPermission|$($testGroup.Id)|*" -or $_ -like "sharedMailboxes-importPermission|$($mailbox.Id)|*" }).Count
    $color = if ($missing.Count -eq 0 -and $extra.Count -eq 0) { 'Green' } else { 'Red' }
    Write-Log "Import with paging vs normal: missing $($missing.Count), extra $($extra.Count) | assignments on the prepared group and mailbox: $prepared (expected about $($users.Count * 3))" $color
    $missing + $extra | Select-Object -First 10 | ForEach-Object { Write-Log "    $_" 'Red' }
}

if ($Prepare -and -not $KeepTestData) {
    Write-Log 'CLEANUP: removing the test data again' 'Yellow'
    Set-TestData -Add $false
}
Remove-Variable token
Write-Log "Log: $logPath" 'Cyan'
