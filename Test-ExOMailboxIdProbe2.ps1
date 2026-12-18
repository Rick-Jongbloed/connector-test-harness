<#
.SYNOPSIS
    Read-only probe (changes nothing): can shared mailboxes be referenced by ExchangeObjectId instead of
    ExternalDirectoryObjectId, and what does that mean for X-AnchorMailbox 'Oid:<id>@<tenant>'?
      1. Does v2.0 Get-Mailbox return ExchangeObjectId (list and per mailbox), and does it differ from ExternalDirectoryObjectId?
      2. Do the cmdlets of the scripts accept ExchangeObjectId as Identity (v2.0 Get-Mailbox, beta Get-MailboxPermission,
         beta Get-RecipientPermission)?
      3. Routing: X-AnchorMailbox 'Oid:<ExternalDirectoryObjectId>@tenant' (current), 'Oid:<ExchangeObjectId>@tenant'
         (what grant/revoke would send when the permission id becomes the ExchangeObjectId) and the system anchor:
         status, error and backend server (X-CalculatedBETarget).
    PowerShell 7. Output: console and results\<timestamp>_MailboxIdProbe\probe.log
#>
param(
    [string]$RepoPath = 'C:\Users\R.Jongbloed\OneDrive - Tools4ever B.V\Documenten\Tools4everGit\personal\HelloID-Conn-Prov-Target-Microsoft-Entra-ID-Exchange-Online',
    [string]$ActionContextPath = '',
    [string]$TestInputPath = '',
    [int]$Mailboxes = 3,
    [int]$Repeat = 3
)
if (-not $ActionContextPath) { $ActionContextPath = Join-Path $PSScriptRoot 'actionContext.json' }
if (-not $TestInputPath) { $TestInputPath = Join-Path $PSScriptRoot 'testinput.json' }

$ErrorActionPreference = 'Stop'
$runFolder = Join-Path $PSScriptRoot "results\$(Get-Date -Format 'yyyy-MM-dd_HHmmss')_MailboxIdProbe"
New-Item -ItemType Directory -Path $runFolder -Force | Out-Null
$logPath = Join-Path $runFolder 'probe.log'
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
$systemAnchor = "APP:SystemMailbox{bb558c35-97f1-4cb9-8ff7-d53741dc928c}@$tenant"

function Invoke-Probe {
    param([string]$Endpoint = 'beta', [string]$Anchor = $systemAnchor, [string]$CmdletName, [hashtable]$Parameters, [string]$Select)
    $headers = @{ Authorization = "Bearer $token"; Accept = 'application/json'; 'client-request-id' = [guid]::NewGuid().ToString(); 'X-AnchorMailbox' = $Anchor }
    $path = if ($Endpoint -eq 'beta') { 'InvokeCommand' } else { 'Mailbox' }
    $uri = "https://outlook.office365.com/adminapi/$Endpoint/$tenant/$path$(if ($Select) { "?`$select=$Select" })"
    # Only the beta InvokeCommand takes ErrorAction (the v2.0 Mailbox endpoint accepts only its own parameters)
    if ($Endpoint -eq 'beta') { $Parameters['ErrorAction'] = 'Stop' }
    $body = @{ CmdletInput = @{ CmdletName = $CmdletName; Parameters = $Parameters } } | ConvertTo-Json -Depth 5 -Compress
    $responseHeaders = $null
    try {
        $response = Invoke-RestMethod -Uri $uri -Method Post -Headers $headers -ContentType 'application/json' -Body ([System.Text.Encoding]::UTF8.GetBytes($body)) -TimeoutSec 60 -ResponseHeadersVariable 'responseHeaders'
        [pscustomobject]@{ Status = 200; Error = "$($response.'@adminapi.errors')"; Value = @($response.value); Next = $response.'@odata.nextLink'; BE = ((("$($responseHeaders['X-CalculatedBETarget'])") -split '[.,]')[0]).ToUpper() }
    }
    catch {
        $status = if ($_.Exception.Response) { [int]$_.Exception.Response.StatusCode } else { $null }
        $detail = "$($_.ErrorDetails.Message)"
        [pscustomobject]@{ Status = $status; Error = (("$($_.Exception.Message) $($detail.Substring(0, [Math]::Min(400, $detail.Length)))" -split "`r?`n")[0]); Value = @(); Next = $null; BE = '' }
    }
}
function Format-Result($r) { "status $($r.Status)$(if ($r.Error) { " | $($r.Error.Substring(0, [Math]::Min(450, $r.Error.Length)))" })$(if ($r.BE) { " | BE $($r.BE)" })" }

#region 1. ExchangeObjectId in the list (v2.0 Get-Mailbox, as permissions.ps1)
Write-Log '1. v2.0 Get-Mailbox list: ExchangeObjectId present?' 'Cyan'
$all = [System.Collections.Generic.List[object]]::new()
$uri = $null; $pages = 0
do {
    $pages++
    $r0 = Invoke-Probe -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' } -Select 'ExternalDirectoryObjectId,DisplayName,RecipientTypeDetails'
    Write-Log "   control, select as the connector (ExternalDirectoryObjectId): $(Format-Result $r0) | $($r0.Value.Count) items"
    foreach ($field in 'ExchangeObjectId', 'Guid', 'ExchangeGuid') {
        $rf = Invoke-Probe -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' } -Select "ExternalDirectoryObjectId,$field,RecipientTypeDetails"
        Write-Log "   v2.0 select $($field): $(Format-Result $rf) | filled for $(@($rf.Value | Where-Object { $_.$field }).Count) of $($rf.Value.Count)"
    }
    $r = Invoke-Probe -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ ResultSize = 'Unlimited' } -Select 'ExchangeObjectId,ExternalDirectoryObjectId,DisplayName,RecipientTypeDetails'
    if ($r.Status -ne 200 -or $r.Error) { Write-Log "   list failed: $(Format-Result $r)" 'Red'; break }
    foreach ($v in $r.Value) { $all.Add($v) }
    # The probe does not follow nextLink with another body; one page is enough for the test tenant
} while ($false)
$shared = @($all | Where-Object { $_.RecipientTypeDetails -eq 'SharedMailbox' })
$withExo = @($shared | Where-Object { -not [string]::IsNullOrEmpty($_.ExchangeObjectId) })
$sameAsEdoid = @($withExo | Where-Object { "$($_.ExchangeObjectId)" -eq "$($_.ExternalDirectoryObjectId)" })
Write-Log ("   shared mailboxes on page 1: {0}, with ExchangeObjectId: {1}, ExchangeObjectId = ExternalDirectoryObjectId: {2}, Guid returned: {3}" -f $shared.Count, $withExo.Count, $sameAsEdoid.Count, @($shared | Where-Object { $_.Guid }).Count)
#endregion

#region 2 + 3 per test mailbox
$testMailboxes = @((Get-Content -LiteralPath $TestInputPath -Raw | ConvertFrom-Json).SharedMailboxes) | Select-Object -First $Mailboxes
foreach ($m in $testMailboxes) {
    $edoid = "$($m.Id)"
    Write-Log "--- $($m.Name) | ExternalDirectoryObjectId $edoid" 'Cyan'
    $r = Invoke-Probe -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ Identity = $edoid } -Select 'ExchangeObjectId,ExternalDirectoryObjectId'
    Write-Log "   v2.0 Get-Mailbox (EDOID): $(Format-Result $r) | ExchangeObjectId [$(if ($r.Value.Count) { $r.Value[0].ExchangeObjectId })]"
    $rb = Invoke-Probe -CmdletName 'Get-Mailbox' -Parameters @{ Identity = $edoid } -Select 'ExchangeObjectId,ExternalDirectoryObjectId,Guid,ExchangeGuid'
    Write-Log "   beta Get-Mailbox (EDOID): $(Format-Result $rb) | ExchangeObjectId [$(if ($rb.Value.Count) { $rb.Value[0].ExchangeObjectId })] Guid [$(if ($rb.Value.Count) { $rb.Value[0].Guid })] ExchangeGuid [$(if ($rb.Value.Count) { $rb.Value[0].ExchangeGuid })]"
    $exo = "$(@(@($r.Value) + @($rb.Value) | Where-Object { $_.ExchangeObjectId } | ForEach-Object { $_.ExchangeObjectId })[0])"
    if (-not $exo) { Write-Log '   no ExchangeObjectId returned: steps 2 and 3 skipped for this mailbox' 'Yellow'; continue }
    Write-Log "   ExchangeObjectId $(if ($exo -eq $edoid) { 'EQUALS' } else { 'DIFFERS FROM' }) ExternalDirectoryObjectId"

    Write-Log '   2. Identity = ExchangeObjectId' 'Cyan'
    $r = Invoke-Probe -Endpoint 'v2.0' -CmdletName 'Get-Mailbox' -Parameters @{ Identity = $exo } -Select 'ExternalDirectoryObjectId'
    Write-Log "      v2.0 Get-Mailbox: $(Format-Result $r)$(if ($r.Value.Count) { " | returns EDOID $($r.Value[0].ExternalDirectoryObjectId)" })"
    $r = Invoke-Probe -CmdletName 'Get-MailboxPermission' -Parameters @{ Identity = $exo } -Select 'User,AccessRights'
    Write-Log "      beta Get-MailboxPermission: $(Format-Result $r) | $($r.Value.Count) entries"
    $r = Invoke-Probe -CmdletName 'Get-RecipientPermission' -Parameters @{ Identity = $exo } -Select 'Trustee,AccessRights'
    Write-Log "      beta Get-RecipientPermission: $(Format-Result $r) | $($r.Value.Count) entries"

    Write-Log '   3. X-AnchorMailbox (Get-RecipientPermission, Identity = EDOID)' 'Cyan'
    $anchorsToTest = [ordered]@{ "Oid:EDOID (current)" = "Oid:$edoid@$tenant"; "Oid:ExchangeObjectId" = "Oid:$exo@$tenant"; 'System' = $systemAnchor }
    foreach ($a in $anchorsToTest.GetEnumerator()) {
        $servers = @()
        $line = ''
        for ($i = 1; $i -le $Repeat; $i++) {
            $r = Invoke-Probe -Anchor $a.Value -CmdletName 'Get-RecipientPermission' -Parameters @{ Identity = $edoid } -Select 'Trustee'
            $servers += $(if ($r.BE) { $r.BE } else { '-' })
            if ($r.Status -ne 200 -or $r.Error) { $line = Format-Result $r }
        }
        Write-Log ("      {0,-22} servers: {1}{2}" -f $a.Key, ($servers -join ', '), $(if ($line) { " | $line" }))
    }
}
#endregion
Write-Log "Log: $logPath"
