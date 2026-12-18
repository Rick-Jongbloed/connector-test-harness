<#
.SYNOPSIS
    Measures how long a Send As change takes to become visible on ANOTHER Exchange backend server.
    This is the time window in which a write via another server can overwrite the change (lost update, see 12-11-2026).

    Per measurement: Add-RecipientPermission via anchor A (System), then poll Get-RecipientPermission via anchor B
    (Oid of the shared mailbox) every PollMs until the permission is visible; then the same for Remove-RecipientPermission.
    Only measurements where A and B are routed to a different backend server (X-CalculatedBETarget) say something about
    propagation; the others are marked SameServer. Changes Send As for one test user on one test mailbox (test tenant).
    Output: results\<timestamp>_Propagation\propagation.jsonl + summary in the console and propagation.log
#>
[CmdletBinding()]
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = (Join-Path $PSScriptRoot 'actionContext.json'),
    [string]$TestInputPath = (Join-Path $PSScriptRoot 'testinput.json'),
    [int]$Count = 100,
    [int]$PollMs = 500,
    [int]$MaxWaitSeconds = 120
)

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_Propagation"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'propagation.log'
$jsonPath = Join-Path $runFolder 'propagation.jsonl'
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
$tokenTime = Get-Date
$token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'

$testInput = Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json
$mailbox = @($testInput.SharedMailboxes)[-1]
$user = @($testInput.Users)[0]
$tenant = $configuration.TenantID
$anchorWrite = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$tenant"
$anchorRead = "Oid:$($mailbox.Id)@$tenant"

function Invoke-Cmdlet {
    param([string]$Anchor, [string]$CmdletName, [hashtable]$Parameters, [string]$Select)
    if (((Get-Date) - $script:tokenTime).TotalMinutes -gt 45) {
        $script:token = Get-MSEntraAccessToken -Certificate (Get-MSEntraCertificate) -Resource 'https://outlook.office365.com'
        $script:tokenTime = Get-Date
    }
    $headers = @{ Authorization = "Bearer $script:token"; Accept = 'application/json'; 'X-AnchorMailbox' = $Anchor; 'client-request-id' = [guid]::NewGuid().ToString() }
    $uri = "https://outlook.office365.com/adminapi/beta/$tenant/InvokeCommand$(if ($Select) { "?`$select=$Select" })"
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $Parameters } } | ConvertTo-Json -Depth 5 -Compress
    $responseHeaders = $null
    $response = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60 -ResponseHeadersVariable 'responseHeaders'
    [pscustomobject]@{
        Value     = @($response.value)
        Errors    = "$($response.'@adminapi.errors')"
        BE        = ("$($responseHeaders['X-CalculatedBETarget'])" -split '[.,]')[0].ToUpper()
        RequestId = "$($responseHeaders['Request-Id'])"
    }
}

function Test-SendAs {
    $result = Invoke-Cmdlet -Anchor $anchorRead -CmdletName 'Get-RecipientPermission' -Parameters @{ Identity = $mailbox.Id; Trustee = $user.Id; ErrorAction = 'Stop' } -Select 'Trustee,AccessRights,AccessControlType,IsInherited'
    $present = @($result.Value | Where-Object { $_.AccessRights -contains 'SendAs' -and "$($_.AccessControlType)" -notin 'Deny', '1' -and -not $_.IsInherited }).Count -gt 0
    [pscustomobject]@{ Present = $present; BE = $result.BE }
}

Write-Log "Mailbox $($mailbox.Name), user $($user.Name), $Count measurements, write anchor System, read anchor Oid of the mailbox" 'Cyan'
$measurements = [System.Collections.Generic.List[object]]::new()
for ($i = 1; $i -le $Count; $i++) {
    foreach ($operation in 'Add', 'Remove') {
        $write = Invoke-Cmdlet -Anchor $anchorWrite -CmdletName "$operation-RecipientPermission" -Parameters @{ Identity = $mailbox.Id; Trustee = $user.Id; AccessRights = 'SendAs'; Confirm = $false; ErrorAction = 'Stop' }
        $writtenAt = [System.Diagnostics.Stopwatch]::StartNew()
        $expected = $operation -eq 'Add'
        $polls = 0
        $readServers = [System.Collections.Generic.HashSet[string]]::new()
        do {
            $polls++
            $check = Test-SendAs
            [void]$readServers.Add($check.BE)
            if ($check.Present -eq $expected) { break }
            Start-Sleep -Milliseconds $PollMs
        } while ($writtenAt.Elapsed.TotalSeconds -lt $MaxWaitSeconds)
        $record = [ordered]@{
            Time        = (Get-Date).ToString('o')
            Index       = $i
            Operation   = $operation
            WriteBE     = $write.BE
            ReadBE      = @($readServers) -join ','
            SameServer  = ($readServers.Count -eq 1 -and $readServers.Contains($write.BE))
            VisibleMs   = $(if ($check.Present -eq $expected) { [int]$writtenAt.Elapsed.TotalMilliseconds } else { $null })
            Polls       = $polls
            WriteError  = $write.Errors
            RequestId   = $write.RequestId
        }
        $measurements.Add([pscustomobject]$record)
        Add-Content -LiteralPath $jsonPath -Value ($record | ConvertTo-Json -Compress)
        Write-Log ("#{0,-4} {1,-6} write={2} read={3} visible after {4} ms ({5} polls){6}" -f $i, $operation, $record.WriteBE, $record.ReadBE, $record.VisibleMs, $polls, $(if ($record.SameServer) { ' [same server]' } else { '' })) $(if ($null -eq $record.VisibleMs) { 'Red' } elseif ($record.SameServer) { 'DarkGray' } else { 'Gray' })
    }
}

$cross = @($measurements | Where-Object { -not $_.SameServer -and $null -ne $_.VisibleMs } | ForEach-Object VisibleMs | Sort-Object)
Write-Log ''
Write-Log "Measurements: $($measurements.Count) | different server: $(@($measurements | Where-Object { -not $_.SameServer }).Count) | never visible within $($MaxWaitSeconds)s: $(@($measurements | Where-Object { $null -eq $_.VisibleMs }).Count)" 'Cyan'
if ($cross.Count) {
    $p = { param($q) $cross[[math]::Min($cross.Count - 1, [math]::Floor($q * $cross.Count))] }
    Write-Log "Propagation to another server (ms): median $(& $p 0.5) | p95 $(& $p 0.95) | p99 $(& $p 0.99) | max $($cross[-1])" 'Cyan'
}
else {
    Write-Log 'No measurements on a different server: the two anchors route to the same backend server, so propagation cannot be measured this way.' 'Yellow'
}
Remove-Variable token
Write-Log "Results: $runFolder" 'Cyan'
